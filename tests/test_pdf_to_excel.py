import importlib.util
import os
import shutil
import subprocess
import sys
from importlib.machinery import SourceFileLoader
from pathlib import Path

import pytest
from openpyxl import load_workbook

SCRIPT = Path(__file__).resolve().parent.parent / "pdf_to_excel.pyw"
# .pyw is not importable by name, so load it explicitly.
_loader = SourceFileLoader("pdf_to_excel", str(SCRIPT))
_spec = importlib.util.spec_from_loader("pdf_to_excel", _loader)
mod = importlib.util.module_from_spec(_spec)
sys.modules["pdf_to_excel"] = mod
_loader.exec_module(mod)

_extract = mod.extract_text_from_pdf


def _extract_in_worker(pdf_path, *args):
    return _extract(pdf_path, *args)


@pytest.fixture(autouse=True)
def _picklable_worker(monkeypatch):
    monkeypatch.setattr(mod, "extract_text_from_pdf", _extract_in_worker)


VALID_A = "0001234-14.2020.8.19.0001"
VALID_B = "1000000-95.2023.5.01.0010"
WRONG_DV = "0001234-15.2020.8.19.0001"


@pytest.mark.parametrize("number", [VALID_A, VALID_B, "00012341420208190001"])
def test_validate_cnj_accepts_valid(number):
    assert mod.validate_cnj(number)


@pytest.mark.parametrize("number", [WRONG_DV, "123", "", "0001234-14.2020.8.19.000"])
def test_validate_cnj_rejects_invalid(number):
    assert not mod.validate_cnj(number)


def test_find_cnj_numbers_dedups_formats_and_filters():
    text = (
        f"Processo {VALID_A}, repetido {VALID_A}, sem máscara 10000009520235010010, "
        f"com espaço 0001234-14. 2020.8.19.0001 e inválido {WRONG_DV}."
    )
    assert mod.find_cnj_numbers(text) == [VALID_A, VALID_B]


@pytest.mark.parametrize("text", [
    "000123414.2020.8.19.0001",
    "0001234 14.2020.8.19.0001",
    "0001234-14 .2020.8.19.0001",
    "0001234-14.20208.19.0001",
    "0001234 -14.2020.8.19.0001",
])
def test_find_cnj_numbers_accepts_irregular_formatting(text):
    assert mod.find_cnj_numbers(f"processo {text} fim") == [VALID_A]


def test_find_cnj_numbers_ignores_table_rows():
    assert mod.find_cnj_numbers("0001234 14.2020 8.19.0001") == []


def test_find_cnj_numbers_accepts_unicode_hyphens():
    for hyphen in "\u2011\u2013\u2212":
        assert mod.find_cnj_numbers(VALID_A.replace("-", hyphen)) == [VALID_A]


def test_find_cnj_numbers_ignores_longer_digit_runs():
    assert mod.find_cnj_numbers("9" + "00012341420208190001") == []


def test_clean_extracted_text():
    assert mod.clean_extracted_text("a\x00b ____ c\n\n d") == "ab c d"
    assert mod.clean_extracted_text("") == ""


def test_split_content_respects_excel_limit():
    limit = mod.EXCEL_CELL_LIMIT
    assert mod.split_content("") == [""]
    assert mod.split_content("x" * (limit + 1)) == ["x" * limit, "x"]
    # Emoji counts as 2 UTF-16 units in Excel.
    chunks = mod.split_content("😀" * limit)
    assert "".join(chunks) == "😀" * limit
    assert all(len(c.encode("utf-16-le")) // 2 <= limit for c in chunks)


def _make_pdf(path, text, password=""):
    doc = mod.fitz.open()
    doc.new_page().insert_text((72, 72), text)
    if password:
        doc.save(path, encryption=mod.fitz.PDF_ENCRYPT_AES_256, user_pw=password, owner_pw=password)
    else:
        doc.save(path)
    doc.close()


def test_process_directory_reads_real_pdfs(tmp_path):
    _make_pdf(tmp_path / "a.pdf", f"Acórdão do processo {VALID_A}, citando {VALID_B}.")
    _make_pdf(tmp_path / f"{VALID_B} - acordao.PDF", f"Cita o processo {VALID_A}.")
    _make_pdf(tmp_path / f"c {VALID_A}.pdf", f"Processo {VALID_B}", password="segredo")
    (tmp_path / "d.pdf").write_bytes(b"isto nao e um pdf")
    (tmp_path / "e.pdf").write_bytes(b"")
    (tmp_path / "h.pdf").write_bytes(b"<html>erro 404</html>")
    good = (tmp_path / "a.pdf").read_bytes()
    cut = good.rfind(b"startxref")
    (tmp_path / "r.pdf").write_bytes(good[:cut] + b"startxref\n9\n%%EOF\n")
    broken = mod.fitz.open()
    page = broken.new_page()
    page.insert_text((72, 72), "texto")
    broken.update_stream(page.get_contents()[0], b"BT /Helv 12 Tf 72 72 Td (texto) Tj ET 1 2 zz9 (")
    broken.save(tmp_path / "s.pdf")
    broken.close()
    _make_pdf(tmp_path / "t.pdf", "depois do danificado")
    blank = mod.fitz.open()
    blank.new_page()
    blank.save(tmp_path / f"{VALID_A} scan.pdf")
    blank.close()
    (tmp_path / "sub").mkdir()
    _make_pdf(tmp_path / "sub" / "x.pdf", f"Subpasta {VALID_B}")

    rows = {r["Título do Arquivo"]: r for r in mod.process_directory(tmp_path)}

    assert rows["a.pdf"]["Status"] == "Sucesso"
    assert rows["a.pdf"]["Número do Processo"] == VALID_A
    assert rows["a.pdf"]["Outros Processos"] == VALID_B
    assert "citando" in rows["a.pdf"]["Conteúdo"]
    assert rows[f"{VALID_B} - acordao.PDF"]["Número do Processo"] == VALID_B
    assert rows[f"{VALID_B} - acordao.PDF"]["Outros Processos"] == VALID_A
    assert rows[f"c {VALID_A}.pdf"]["Status"] == "Criptografado"
    assert rows[f"c {VALID_A}.pdf"]["Número do Processo"] == VALID_A
    assert rows["d.pdf"]["Status"] == "Erro"
    assert rows["d.pdf"]["Número do Processo"] == ""
    assert rows["e.pdf"]["Detalhes"] == "Arquivo vazio."
    assert rows["h.pdf"]["Status"] == "Erro"
    assert rows["h.pdf"]["Detalhes"] == "O arquivo não é um PDF."
    assert rows["r.pdf"]["Status"] == "Sucesso"
    assert "PDF danificado" in rows["r.pdf"]["Detalhes"]
    assert "PDF danificado" in rows["s.pdf"]["Detalhes"]
    assert rows["t.pdf"]["Detalhes"] == ""
    assert rows["t.pdf"]["Número do Processo"] == mod.CNJ_NOT_FOUND
    assert rows[f"{VALID_A} scan.pdf"]["Status"] == "Sem texto"
    assert rows[f"{VALID_A} scan.pdf"]["Número do Processo"] == VALID_A
    assert rows[str(Path("sub", "x.pdf"))]["Número do Processo"] == VALID_B


def _crash_on_bad(pdf_path, *args):
    if pdf_path.name == "bad.pdf":
        os._exit(1)
    return _extract(pdf_path, *args)


@pytest.mark.parametrize("good", [3, 30])
def test_process_directory_survives_worker_crash(tmp_path, monkeypatch, good):
    for i in range(good):
        _make_pdf(tmp_path / f"p{i:02}.pdf", f"Processo {VALID_A}")
    _make_pdf(tmp_path / "bad.pdf", "derruba o worker")
    monkeypatch.setattr(mod.os, "cpu_count", lambda: 4)
    monkeypatch.setattr(mod, "extract_text_from_pdf", _crash_on_bad)

    rows = {r["Título do Arquivo"]: r["Status"] for r in mod.process_directory(tmp_path)}

    assert rows.pop("bad.pdf") == "Erro"
    assert len(rows) == good and set(rows.values()) == {"Sucesso"}


def _link_dir(link, target):
    if sys.platform == "win32":
        import _winapi
        _winapi.CreateJunction(str(target), str(link))
    else:
        os.symlink(target, link, target_is_directory=True)


def test_get_pdf_files_skips_linked_copies(tmp_path):
    (tmp_path / "sub").mkdir()
    _make_pdf(tmp_path / "sub" / "x.pdf", "texto")
    _link_dir(tmp_path / "sub" / "loop", tmp_path / "sub")

    files = mod.get_pdf_files(tmp_path)

    assert [f.relative_to(tmp_path) for f in files] == [Path("sub/x.pdf")]


def test_ocr_available_needs_portuguese(tmp_path, monkeypatch):
    def no_tesseract():
        raise RuntimeError("sem tesseract")

    monkeypatch.setenv("ProgramFiles", str(tmp_path / "vazio"))
    monkeypatch.setattr(mod.fitz, "get_tessdata", no_tesseract)
    assert not mod.ocr_available()
    monkeypatch.setattr(mod.fitz, "get_tessdata", lambda: str(tmp_path))
    assert not mod.ocr_available()
    (tmp_path / "por.traineddata").write_bytes(b"")
    assert mod.ocr_available()


def test_ocr_available_finds_default_windows_install(tmp_path, monkeypatch):
    tessdata = tmp_path / "Tesseract-OCR" / "tessdata"
    tessdata.mkdir(parents=True)
    (tessdata / "por.traineddata").write_bytes(b"")
    monkeypatch.setenv("ProgramFiles", str(tmp_path))
    monkeypatch.setenv("TESSDATA_PREFIX", "")

    assert mod.ocr_available()
    assert os.environ["TESSDATA_PREFIX"] == str(tessdata)


def test_main_turns_on_ocr_when_tesseract_is_installed(tmp_path, monkeypatch):
    (tmp_path / "pdfs").mkdir()
    calls = []
    monkeypatch.setattr(mod, "ocr_available", lambda: True)
    monkeypatch.setattr(mod, "process_directory", lambda folder, ocr: calls.append(ocr) or [])

    assert mod.main(tmp_path) == 1
    assert calls == [True]


def test_extract_uses_ocr_only_on_pages_without_text(tmp_path, monkeypatch):
    scan = tmp_path / "scan.pdf"
    blank = mod.fitz.open()
    blank.new_page()
    blank.save(scan)
    blank.close()

    def no_tesseract(*args, **kwargs):
        raise RuntimeError("sem tesseract")

    monkeypatch.setattr(mod.fitz.Page, "get_textpage_ocr", no_tesseract)

    assert _extract(scan, "scan.pdf", False)["Status"] == "Sem texto"
    row = _extract(scan, "scan.pdf", True)
    assert row["Status"] == "Erro" and row["Detalhes"].startswith("OCR falhou")

    _make_pdf(tmp_path / "t.pdf", "texto")
    row = _extract(tmp_path / "t.pdf", "t.pdf", True)
    assert row["Status"] == "Sucesso" and row["Detalhes"] == ""


def test_extract_warns_about_scanned_pages_it_could_not_read(tmp_path):
    doc = mod.fitz.open()
    doc.new_page().insert_text((72, 72), "texto")
    pix = mod.fitz.Pixmap(mod.fitz.csRGB, mod.fitz.IRect(0, 0, 10, 10))
    doc.new_page().insert_image(mod.fitz.Rect(0, 0, 100, 100), pixmap=pix)
    doc.save(tmp_path / "misto.pdf")
    doc.close()

    row = _extract(tmp_path / "misto.pdf", "misto.pdf", False)

    assert row["Status"] == "Sucesso"
    assert "1 de 2 páginas" in row["Detalhes"]


def test_extract_counts_inline_image_pages(tmp_path):
    doc = mod.fitz.open()
    page = doc.new_page()
    page.insert_text((72, 72), "x")
    inline = b"q 100 0 0 100 0 0 cm BI /W 4 /H 4 /CS /RGB /BPC 8 ID " + b"\x80" * 48 + b" EI Q"
    doc.update_stream(page.get_contents()[0], inline)
    doc.save(tmp_path / "inline.pdf")
    doc.close()

    row = _extract(tmp_path / "inline.pdf", "inline.pdf", False)

    assert row["Status"] == "Sem texto"
    assert "1 de 1 páginas" in row["Detalhes"]


def test_main_exit_codes_and_no_temp_left(tmp_path):
    out = tmp_path / "processos_extraidos.xlsx"
    assert mod.main(tmp_path) == 1
    assert (tmp_path / "pdfs").is_dir()
    assert mod.main(tmp_path) == 1
    assert not out.exists()

    _make_pdf(tmp_path / "pdfs" / "a.pdf", f"Processo {VALID_A}")
    assert mod.main(tmp_path) == 0
    assert sorted(p.name for p in tmp_path.iterdir()) == ["pdfs", out.name]

    row = [c.value for c in load_workbook(out).active[2]]
    assert row[1] == VALID_A and row[3] == "Sucesso"


def test_main_stops_when_output_is_open(tmp_path, monkeypatch):
    (tmp_path / "pdfs").mkdir()
    _make_pdf(tmp_path / "pdfs" / "a.pdf", f"Processo {VALID_A}")
    out = tmp_path / "processos_extraidos.xlsx"
    out.write_bytes(b"antigo")

    def locked(*args, **kwargs):
        raise PermissionError("aberta no Excel")

    monkeypatch.setattr(mod, "open", locked, raising=False)

    assert mod.main(tmp_path) == 1
    assert out.read_bytes() == b"antigo"


def test_script_runs_without_options_and_refuses_old_ones(tmp_path):
    script = tmp_path / SCRIPT.name
    shutil.copy(SCRIPT, script)
    (tmp_path / "pdfs").mkdir()
    _make_pdf(tmp_path / "pdfs" / "a.pdf", f"Processo {VALID_A}")
    out = tmp_path / "processos_extraidos.xlsx"
    flags = subprocess.CREATE_NO_WINDOW if sys.platform == "win32" else 0

    def run(*args):
        cmd = [sys.executable, str(script), *args]
        return subprocess.run(cmd, capture_output=True, timeout=120, creationflags=flags).returncode

    assert run("-i", "outra_pasta") == 1
    assert not out.exists()
    assert run() == 0
    assert [c.value for c in load_workbook(out).active[2]][1] == VALID_A


def test_script_explains_missing_pymupdf(tmp_path):
    script = tmp_path / SCRIPT.name
    shutil.copy(SCRIPT, script)
    (tmp_path / "pdfs").mkdir()
    (tmp_path / "pymupdf.py").write_text("raise ImportError('sem pymupdf')")
    flags = subprocess.CREATE_NO_WINDOW if sys.platform == "win32" else 0

    result = subprocess.run([sys.executable, "-B", str(script)], capture_output=True, timeout=120, creationflags=flags)

    assert result.returncode == 1
    assert b"ausente: pymupdf." in result.stdout


def test_export_to_excel_keeps_data_when_output_is_locked(tmp_path, monkeypatch):
    out = tmp_path / "out.xlsx"
    out.write_bytes(b"antigo")
    real_replace = os.replace

    def locked(src, dst):
        if Path(dst) == out:
            raise PermissionError("arquivo aberto")
        return real_replace(src, dst)

    monkeypatch.setattr(mod.os, "replace", locked)
    row = mod.make_row(Path("a.pdf"), "a.pdf", "Sucesso", text="x")

    saved = mod.export_to_excel([row], out)

    assert saved != out and saved.exists()
    assert out.read_bytes() == b"antigo"
    assert sorted(p.name for p in tmp_path.iterdir()) == sorted(["out.xlsx", saved.name])


def _row(title, number, others, content):
    return dict(zip(mod.COLUMNS, [title, number, others, "Sucesso", "", content]))


def test_export_to_excel_strips_invalid_xml_and_caps_other_numbers(tmp_path):
    others = "; ".join([VALID_B] * 1500)
    out = tmp_path / "out.xlsx"
    assert mod.export_to_excel([_row("a\x1bb.pdf", VALID_A, others, "A\uffffB\ud800C")], out)

    values = [c.value for c in load_workbook(out).active[2]]
    assert values[0] == "ab.pdf"
    assert values[-1] == "ABC"
    assert len(values[2]) <= mod.EXCEL_CELL_LIMIT and values[2].endswith(VALID_B)
    assert "números omitidos" in values[4]


def test_export_to_excel_splits_long_content_and_blocks_formulas(tmp_path):
    out = tmp_path / "out.xlsx"
    assert mod.export_to_excel([_row("=cmd.pdf", VALID_A, "", "y" * (mod.EXCEL_CELL_LIMIT + 5))], out)

    ws = load_workbook(out).active
    header = [c.value for c in ws[1]]
    assert header[-2:] == ["Conteúdo", "Conteúdo (2)"]
    values = [c.value for c in ws[2]]
    assert values[0] == "=cmd.pdf"
    assert ws.cell(2, 1).data_type == "s"
    assert ws.cell(2, 1).quotePrefix
    assert len(values[-1]) == 5
