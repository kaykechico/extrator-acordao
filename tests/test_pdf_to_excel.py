import importlib.util
import os
import time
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


def _make_image_pdf(path, pages, text=""):
    doc = mod.fitz.open()
    pix = mod.fitz.Pixmap(mod.fitz.csRGB, mod.fitz.IRect(0, 0, 10, 10))
    for _ in range(pages):
        page = doc.new_page()
        page.insert_image(mod.fitz.Rect(0, 0, 100, 100), pixmap=pix)
        if text:
            page.insert_text((72, 200), text)
    doc.save(path)
    doc.close()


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


def _no_default_tesseract(monkeypatch, folder):
    for name in ("ProgramFiles", "ProgramFiles(x86)", "LOCALAPPDATA"):
        monkeypatch.setenv(name, str(folder))
    monkeypatch.delenv("TESSDATA_PREFIX", raising=False)


def test_ocr_available_needs_portuguese(tmp_path, monkeypatch):
    def no_tesseract():
        raise RuntimeError("sem tesseract")

    _no_default_tesseract(monkeypatch, tmp_path / "vazio")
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
    _no_default_tesseract(monkeypatch, tmp_path / "vazio")
    monkeypatch.setattr(mod.fitz, "get_tessdata", lambda: str(tmp_path / "vazio"))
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
    _make_image_pdf(scan, 1)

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
    assert "1 de 1 página é imagem" in row["Detalhes"]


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


def test_clean_extracted_text_keeps_words_apart_and_fixes_ligatures():
    assert mod.clean_extracted_text("palavra1\x0cpalavra2") == "palavra1 palavra2"
    assert mod.clean_extracted_text("palavra1\x0bpalavra2") == "palavra1 palavra2"
    assert mod.clean_extracted_text("\ufb01m do \ufb02uxo") == "fim do fluxo"


@pytest.mark.parametrize("text", ["001234-14.2020.8.19.0001", "001234- 14.2020.8.19.0001"])
def test_find_cnj_numbers_restores_missing_leading_zero(text):
    assert mod.find_cnj_numbers(f"Nº: {text} fim") == [VALID_A]


@pytest.mark.parametrize("text", [
    "0001234-14.\xa02020.8.19.0001.pdf",
    "0001234-14.  2020.8.19.0001.pdf",
    "0001234\xad14.2020.8.19.0001",
    "0001234-14.2020\u200b.8.19.0001",
])
def test_find_cnj_numbers_normalizes_unicode_spaces(text):
    assert mod.find_cnj_numbers(text) == [VALID_A]


def test_find_cnj_numbers_splits_glued_numbers():
    assert mod.find_cnj_numbers(f"tabela {VALID_A}{VALID_B} fim") == [VALID_A, VALID_B]


def test_validate_cnj_rejects_non_ascii_digits():
    digits = "".join(chr(0x660 + int(d)) for d in "00012341420208190001")
    assert not mod.validate_cnj(digits)


def test_make_row_keeps_every_number_from_the_file_name():
    row = mod.make_row(Path(f"{VALID_A} e {VALID_B}.pdf"), "x.pdf", "Criptografado")
    assert row["Número do Processo"] == VALID_A
    assert row["Outros Processos"] == VALID_B


def _fake_text(monkeypatch, raw, ocr_text="texto do OCR", fail_first=False):
    real_get_text = mod.fitz.Page.get_text
    calls = []

    def get_text(self, *args, **kwargs):
        if "textpage" in kwargs:
            return ocr_text
        return raw if not args else real_get_text(self, *args, **kwargs)

    def get_textpage_ocr(self, **kwargs):
        calls.append(kwargs)
        if fail_first and len(calls) == 1:
            raise RuntimeError("falha local")
        return object()

    monkeypatch.setattr(mod.fitz.Page, "get_text", get_text)
    monkeypatch.setattr(mod.fitz.Page, "get_textpage_ocr", get_textpage_ocr)
    return calls


def test_extract_flags_garbled_text_and_reads_it_with_ocr(tmp_path, monkeypatch):
    _make_pdf(tmp_path / "g.pdf", "x")
    _fake_text(monkeypatch, "\x01\x02\x03" * 20 + " carimbo legível")

    row = _extract(tmp_path / "g.pdf", "g.pdf", False)
    assert row["Status"] == "Sucesso" and "codificação ilegível" in row["Detalhes"]

    row = _extract(tmp_path / "g.pdf", "g.pdf", True)
    assert row["Conteúdo"] == "texto do OCR" and row["Detalhes"] == ""


def test_extract_treats_signature_lines_as_empty(tmp_path, monkeypatch):
    _make_image_pdf(tmp_path / "s.pdf", 1, text="_____")

    row = _extract(tmp_path / "s.pdf", "s.pdf", False)
    assert row["Status"] == "Sem texto" and "1 de 1 página é imagem" in row["Detalhes"]

    calls = _fake_text(monkeypatch, "_____ \x00")
    assert _extract(tmp_path / "s.pdf", "s.pdf", True)["Conteúdo"] == "texto do OCR"
    assert calls


def test_extract_keeps_trying_ocr_after_one_page_fails(tmp_path, monkeypatch):
    _make_image_pdf(tmp_path / "m.pdf", 3)
    _fake_text(monkeypatch, "", ocr_text="lido", fail_first=True)

    row = _extract(tmp_path / "m.pdf", "m.pdf", True)

    assert row["Status"] == "Sucesso" and row["Conteúdo"] == "lido lido"
    assert row["Detalhes"].startswith("OCR falhou em 1 página: falha local")


def test_extract_skips_ocr_on_blank_pages(tmp_path, monkeypatch):
    blank = mod.fitz.open()
    blank.new_page()
    blank.save(tmp_path / "b.pdf")
    blank.close()
    calls = _fake_text(monkeypatch, "")

    assert _extract(tmp_path / "b.pdf", "b.pdf", True)["Status"] == "Sem texto"
    assert not calls


def _symlink_or_skip(link, target, is_dir):
    try:
        os.symlink(target, link, target_is_directory=is_dir)
    except OSError:
        pytest.skip("sem permissão para criar link simbólico")


def test_get_pdf_files_follows_directory_symlinks_once(tmp_path):
    outside, root = tmp_path / "fora", tmp_path / "pdfs"
    outside.mkdir()
    root.mkdir()
    _make_pdf(outside / "y.pdf", "texto")
    _symlink_or_skip(root / "link", outside, True)
    assert [f.relative_to(root) for f in mod.get_pdf_files(root)] == [Path("link", "y.pdf")]

    _symlink_or_skip(root / "y_link.pdf", outside / "y.pdf", False)
    assert len(mod.get_pdf_files(root)) == 1


def test_get_pdf_files_logs_unreadable_folders(tmp_path, caplog):
    assert mod.get_pdf_files(tmp_path / "nao_existe") == []
    assert "nao_existe" in caplog.text


def test_process_directory_survives_missing_file(tmp_path, monkeypatch):
    _make_pdf(tmp_path / "a.pdf", "texto")
    real = mod.get_pdf_files
    monkeypatch.setattr(mod, "get_pdf_files", lambda folder: real(folder) + [folder / "sumiu.pdf"])

    rows = {r["Título do Arquivo"]: r["Status"] for r in mod.process_directory(tmp_path)}

    assert rows == {"a.pdf": "Sucesso", "sumiu.pdf": "Erro"}


def test_process_directory_never_starts_more_workers_than_files(tmp_path, monkeypatch):
    _make_pdf(tmp_path / "a.pdf", "texto")
    with open(tmp_path / "a.pdf", "ab") as f:
        f.write(b"\n%" + b"0" * 3_000_000)
    seen = []

    class Spy(mod.ProcessPoolExecutor):
        def __init__(self, workers, **kwargs):
            seen.append(workers)
            super().__init__(workers, **kwargs)

    monkeypatch.setattr(mod, "ProcessPoolExecutor", Spy)
    monkeypatch.setattr(mod.os, "cpu_count", lambda: 8)

    mod.process_directory(tmp_path)

    assert seen == [1]


def test_ocr_available_finds_user_install_and_parent_prefix(tmp_path, monkeypatch):
    monkeypatch.setattr(mod.fitz, "get_tessdata", lambda: str(tmp_path / "vazio"))
    _no_default_tesseract(monkeypatch, tmp_path / "vazio")
    user = tmp_path / "local" / "Programs" / "Tesseract-OCR" / "tessdata"
    user.mkdir(parents=True)
    (user / "por.traineddata").write_bytes(b"")
    monkeypatch.setenv("LOCALAPPDATA", str(tmp_path / "local"))
    assert mod.ocr_available()
    assert os.environ["TESSDATA_PREFIX"] == str(user)

    _no_default_tesseract(monkeypatch, tmp_path / "vazio")
    monkeypatch.setenv("TESSDATA_PREFIX", str(user.parent))
    assert mod.ocr_available()
    assert os.environ["TESSDATA_PREFIX"] == str(user)


def test_export_to_excel_handles_empty_list_long_titles_and_hidden_formulas(tmp_path):
    out = tmp_path / "out.xlsx"
    assert mod.export_to_excel([], out) == out

    long_title = "t" * (mod.EXCEL_CELL_LIMIT + 10)
    assert mod.export_to_excel([_row(" =1+1.pdf", VALID_A, "\n=HYPERLINK(1)", "x"), _row(long_title, "", "", "")], out)
    ws = load_workbook(out).active
    assert ws.cell(2, 1).quotePrefix and ws.cell(2, 3).quotePrefix
    assert len(ws.cell(3, 1).value) <= mod.EXCEL_CELL_LIMIT


def test_split_content_cuts_at_word_boundary():
    text = "palavra " * 8000
    chunks = mod.split_content(text)
    assert "".join(chunks) == text and len(chunks) == 2
    assert chunks[0].endswith(" ") and len(chunks[0]) <= mod.EXCEL_CELL_LIMIT


def test_setup_console_gives_up_when_console_cannot_open(monkeypatch):
    import ctypes

    freed = []

    class Kernel32:
        GetConsoleWindow = staticmethod(lambda: 0)
        AllocConsole = staticmethod(lambda: 1)
        FreeConsole = staticmethod(lambda: freed.append(1))

    def no_console(*args, **kwargs):
        raise OSError("sem console")

    monkeypatch.setattr(mod.sys, "platform", "win32")
    monkeypatch.setattr(ctypes, "windll", type("W", (), {"kernel32": Kernel32}), raising=False)
    monkeypatch.setattr(mod, "open", no_console, raising=False)

    assert mod.setup_console() is False
    assert freed


def test_script_logs_any_character_when_output_is_redirected(tmp_path):
    script = tmp_path / SCRIPT.name
    shutil.copy(SCRIPT, script)
    (tmp_path / "pdfs").mkdir()
    (tmp_path / "pdfs" / "№ teste.pdf").write_bytes(b"nao e pdf")
    flags = subprocess.CREATE_NO_WINDOW if sys.platform == "win32" else 0
    env = {**os.environ, "PYTHONIOENCODING": "cp1252"}

    result = subprocess.run([sys.executable, "-B", str(script)], capture_output=True, timeout=120,
                            creationflags=flags, env=env)

    assert "№ teste.pdf".encode() in result.stdout
    assert b"Logging error" not in result.stderr


def test_main_checks_output_folder_and_pdfs_path_before_work(tmp_path, monkeypatch):
    (tmp_path / "pdfs").write_text("")
    assert mod.main(tmp_path) == 1

    (tmp_path / "pdfs").unlink()
    (tmp_path / "pdfs").mkdir()
    calls = []
    monkeypatch.setattr(mod, "process_directory", lambda folder, ocr: calls.append(1) or [])

    def read_only(*args, **kwargs):
        raise PermissionError("somente leitura")

    monkeypatch.setattr(mod, "open", read_only, raising=False)
    assert mod.main(tmp_path) == 1
    assert not calls


def test_split_content_stays_fast_on_huge_text():
    text = "palavra " * 3_000_000
    start = time.perf_counter()
    chunks = mod.split_content(text)
    assert time.perf_counter() - start < 3
    assert "".join(chunks) == text and all(len(c) <= mod.EXCEL_CELL_LIMIT for c in chunks)


def test_extract_does_not_flag_windows_quotes_as_garbled(tmp_path, monkeypatch):
    _make_pdf(tmp_path / "q.pdf", "x")
    _fake_text(monkeypatch, "\x93aspas\x94 " * 6 + "texto normal com" + "\x0c" * 3)

    assert _extract(tmp_path / "q.pdf", "q.pdf", False)["Detalhes"] == ""


def _make_stamped_scan(path, text="Assinado eletronicamente"):
    doc = mod.fitz.open()
    page = doc.new_page()
    pix = mod.fitz.Pixmap(mod.fitz.csRGB, mod.fitz.IRect(0, 0, 10, 10))
    page.insert_image(page.rect, pixmap=pix, keep_proportion=False)
    page.insert_textbox(page.rect, text)
    doc.save(path)
    doc.close()


def test_extract_reads_stamped_scan_with_ocr(tmp_path, monkeypatch):
    pdf = tmp_path / "scan.pdf"
    _make_stamped_scan(pdf)
    calls = _fake_text(monkeypatch, "Assinado eletronicamente", f"Assinado eletronicamente {VALID_A}")

    row = _extract(pdf, "scan.pdf", True)

    assert calls == [{"language": "por", "dpi": 300, "full": False}]
    assert row["Número do Processo"] == VALID_A and row["Detalhes"] == ""


def test_extract_warns_when_stamped_scan_was_not_read(tmp_path, monkeypatch):
    pdf = tmp_path / "scan.pdf"
    _make_stamped_scan(pdf)
    row = _extract(pdf, "scan.pdf", False)
    assert row["Status"] == "Sucesso" and "1 de 1 página tem imagem que pode conter texto não lido" in row["Detalhes"]

    def broken(*args, **kwargs):
        raise RuntimeError("sem tesseract")

    monkeypatch.setattr(mod.fitz.Page, "get_textpage_ocr", broken)
    row = _extract(pdf, "scan.pdf", True)
    assert row["Conteúdo"] == "Assinado eletronicamente"
    assert "OCR falhou" in row["Detalhes"] and "texto não lido" in row["Detalhes"]


@pytest.mark.parametrize("rotation", [0, 90, 180, 270])
def test_has_unread_image_handles_rotated_pages(rotation):
    doc = mod.fitz.open()
    page = doc.new_page(width=600, height=800)
    pix = mod.fitz.Pixmap(mod.fitz.csRGB, mod.fitz.IRect(0, 0, 10, 10))
    page.insert_image(mod.fitz.Rect(0, 740, 600, 800), pixmap=pix, keep_proportion=False)
    page.set_rotation(rotation)
    assert mod.has_unread_image(page)
    doc.close()


@pytest.mark.parametrize("height, reads", [(80, True), (20, False)])
def test_extract_reads_images_inside_text_pages(tmp_path, monkeypatch, height, reads):
    doc = mod.fitz.open()
    page = doc.new_page(width=600, height=800)
    page.insert_textbox(mod.fitz.Rect(0, 0, 600, 600), "palavra " * 200)
    pix = mod.fitz.Pixmap(mod.fitz.csRGB, mod.fitz.IRect(0, 0, 10, 10))
    page.insert_image(mod.fitz.Rect(0, 700, 600, 700 + height), pixmap=pix, keep_proportion=False)
    doc.save(tmp_path / "print.pdf")
    doc.close()
    calls = []
    monkeypatch.setattr(mod.fitz.Page, "get_textpage_ocr", lambda self, **kwargs: calls.append(kwargs) or self.get_textpage())

    row = _extract(tmp_path / "print.pdf", "print.pdf", True)

    assert [call["full"] for call in calls] == ([False] if reads else [])
    assert row["Conteúdo"].count("palavra") == 200


@pytest.mark.parametrize("rotation", [0, 90])
def test_has_unread_image_skips_scan_with_short_text_layer(rotation):
    doc = mod.fitz.open()
    page = doc.new_page()
    pix = mod.fitz.Pixmap(mod.fitz.csRGB, mod.fitz.IRect(0, 0, 10, 10))
    page.insert_image(page.rect, pixmap=pix, keep_proportion=False)
    page.insert_text((72, 700), "certidão", render_mode=3)
    page.set_rotation(rotation)
    assert not mod.has_unread_image(page)
    doc.close()


def test_extract_keeps_digital_text_with_unmapped_symbols(tmp_path, monkeypatch):
    _make_stamped_scan(tmp_path / "s.pdf")
    calls = _fake_text(monkeypatch, f"\ufffd valor {VALID_A}", "texto trocado")

    row = _extract(tmp_path / "s.pdf", "s.pdf", True)

    assert not calls and row["Número do Processo"] == VALID_A
    assert "texto não lido" in row["Detalhes"]


def test_extract_trusts_full_page_image_with_enough_text(tmp_path):
    _make_stamped_scan(tmp_path / "ok.pdf", "palavra " * 100)
    assert _extract(tmp_path / "ok.pdf", "ok.pdf", False)["Detalhes"] == ""


@pytest.mark.parametrize("name, warns", [
    (WRONG_DV, True), (WRONG_DV.replace("-", "\u2013"), True), ("000123-15.2020.8.19.0001", True),
    ("00012341520208190001", True), (VALID_A, False), ("acórdão 2020-01-15", False),
    ("relatorio 12345-6.2021", False),
])
def test_make_row_warns_about_invalid_number_in_file_name(name, warns):
    row = mod.make_row(Path(f"{name}.pdf"), "x.pdf", "Sucesso", "", f"cita {VALID_A}")
    assert row["Número do Processo"] == VALID_A
    assert ("nome do arquivo" in row["Detalhes"]) == warns
