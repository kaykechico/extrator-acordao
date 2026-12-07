import importlib.util
import logging
import multiprocessing
import os
import re
import sys
import threading
import time
from collections import Counter
from concurrent.futures import ProcessPoolExecutor, as_completed
from concurrent.futures.process import BrokenProcessPool
from pathlib import Path

try:
    import pymupdf as fitz
except ImportError:
    fitz = None
else:
    fitz.TOOLS.mupdf_display_errors(False)

FIND_CNJ_PATTERN = re.compile(
    r"(?<!\d)\d{7}(?:\s?[-\u2010-\u2015\u2212]?\s?\d{2}\s?\.\s?\d{4}(?:\s?\.\s?)?\d\s?\.\s?\d{2}\s?\.\s?\d{4}|\d{13})(?!\d)",
    re.ASCII,
)
ILLEGAL_XML_CHARS = re.compile(r"[\x00-\x08\x0b\x0c\x0e-\x1f\x7f-\x9f\ud800-\udfff\ufffe\uffff]")
UNDERSCORES_PATTERN = re.compile(r"_{3,}")
EXCEL_INJECTION = re.compile(r"^[=+\-@\t\r]")

BASE_DIR = Path(__file__).resolve().parent
CNJ_NOT_FOUND = "Não localizado"
EXCEL_CELL_LIMIT = 32767
OCR_LANGUAGE = "por"
SUCCESS, ENCRYPTED, EMPTY, ERROR = "Sucesso", "Criptografado", "Sem texto", "Erro"
COLUMNS = ["Título do Arquivo", "Número do Processo", "Outros Processos", "Status", "Detalhes", "Conteúdo"]

logger = logging.getLogger(__name__)


def setup_console() -> bool:
    if sys.platform != "win32":
        return False
    import ctypes
    kernel32 = ctypes.windll.kernel32
    if kernel32.GetConsoleWindow() or not kernel32.AllocConsole():
        return False
    try:
        sys.stdout = sys.stderr = open("CONOUT$", "w", encoding="utf-8", buffering=1)
    except OSError:
        pass
    return True


def wait_before_closing(seconds: int = 60) -> None:
    import msvcrt
    while msvcrt.kbhit():
        msvcrt.getwch()
    print(f"\nPressione qualquer tecla para fechar (fecha sozinha em {seconds} s)...", flush=True)
    deadline = time.monotonic() + seconds
    while time.monotonic() < deadline and not msvcrt.kbhit():
        time.sleep(0.1)


def clean_extracted_text(text: str) -> str:
    return " ".join(UNDERSCORES_PATTERN.sub(" ", ILLEGAL_XML_CHARS.sub("", text)).split())


def validate_cnj(number: str) -> bool:
    digits = re.sub(r"\D", "", number)
    return len(digits) == 20 and int(digits[:7] + digits[9:] + digits[7:9]) % 97 == 1


def find_cnj_numbers(text: str) -> list[str]:
    found = {}
    for match in FIND_CNJ_PATTERN.findall(text):
        d = re.sub(r"\D", "", match)
        if validate_cnj(d):
            found[f"{d[:7]}-{d[7:9]}.{d[9:13]}.{d[13]}.{d[14:16]}.{d[16:]}"] = None
    return list(found)


def make_row(path: Path, name: str, status: str, details: str = "", text: str = "") -> dict:
    in_name, in_text = find_cnj_numbers(path.name), find_cnj_numbers(text)
    number = (in_name or in_text or [CNJ_NOT_FOUND if text else ""])[0]
    others = "; ".join(n for n in in_text if n != number)
    return dict(zip(COLUMNS, [name, number, others, status, details, text]))


def extract_text_from_pdf(path: Path, name: str, ocr: bool = False) -> dict:
    try:
        fitz.TOOLS.reset_mupdf_warnings()
        with fitz.open(path) as doc:
            if not doc.is_pdf:
                return make_row(path, name, ERROR, "O arquivo não é um PDF.")
            if doc.needs_pass:
                return make_row(path, name, ENCRYPTED)
            pages, ocr_error, scanned = [], "", 0
            for page in doc:
                text = page.get_text()
                if ocr and not ocr_error and not text.strip():
                    try:
                        text = page.get_text(textpage=page.get_textpage_ocr(language=OCR_LANGUAGE, full=True))
                    except Exception as e:
                        ocr_error = f"OCR falhou: {e}"
                scanned += not text.strip() and any(b["type"] == 1 for b in page.get_text("dict")["blocks"])
                pages.append(text)
            unread = f"{scanned} de {len(pages)} páginas são imagem sem texto lido." if scanned else ""
            damaged = doc.is_repaired or bool(fitz.TOOLS.mupdf_warnings())
    except fitz.EmptyFileError:
        return make_row(path, name, ERROR, "Arquivo vazio.")
    except fitz.FileDataError:
        return make_row(path, name, ERROR, "Arquivo danificado ou não é um PDF.")
    except Exception as e:
        return make_row(path, name, ERROR, str(e))
    text = clean_extracted_text(" ".join(pages))
    details = " ".join(filter(None, [ocr_error, unread, "PDF danificado: o texto pode estar incompleto." if damaged else ""]))
    return make_row(path, name, SUCCESS if text else ERROR if ocr_error else EMPTY, details, text)


def get_pdf_files(input_dir: Path) -> list[Path]:
    candidates, seen_dirs = [], set()
    for root, dirs, names in os.walk(input_dir):
        real = os.path.realpath(root)
        if real in seen_dirs:
            dirs.clear()
            continue
        seen_dirs.add(real)
        candidates += [Path(root, name) for name in names]
    files = {}
    for p in sorted(candidates, key=lambda p: (len(p.parts), p)):
        if p.suffix.lower() == ".pdf" and p.is_file():
            files.setdefault(os.path.realpath(p), p)
    return sorted(files.values())


def process_directory(input_dir: Path, ocr: bool = False) -> list[dict]:
    files = get_pdf_files(input_dir)
    total = len(files)
    logger.info(f"Total de PDFs encontrados: {total}")
    if not files:
        return []

    rows = []
    interval = min(50, max(5, total // 10)) if total >= 10 else 1

    def add(row: dict) -> None:
        rows.append(row)
        n = len(rows)
        if row["Status"] != SUCCESS or row["Detalhes"]:
            log = logger.error if row["Status"] == ERROR else logger.warning
            log(f"[{n}/{total}] {row['Status']}: {row['Título do Arquivo']} {row['Detalhes']}".rstrip())
        if n == total or n % interval == 0:
            logger.info(f"Progresso: {n}/{total} arquivos ({n * 100 // total}%)")

    max_workers = min(8, os.cpu_count() or 1)
    size = sum(p.stat().st_size for p in files)
    workers = min(max_workers, total) if ocr else max(1, min(max_workers, max(total // 10, size // 1_000_000)))
    jobs = [(p, str(p.relative_to(input_dir)), ocr) for p in files]
    spawn = multiprocessing.get_context("spawn")

    pending = []
    with ProcessPoolExecutor(workers, mp_context=spawn) as pool:
        futures = {}
        for job in jobs:
            try:
                futures[pool.submit(extract_text_from_pdf, *job)] = job
            except BrokenProcessPool:
                pending.append(job)
        for future in as_completed(futures):
            try:
                add(future.result())
            except BrokenProcessPool:
                pending.append(futures[future])
            except Exception as e:
                add(make_row(*futures[future][:2], ERROR, str(e)))

    while pending:
        with ProcessPoolExecutor(1, mp_context=spawn) as pool:
            while pending:
                job = pending.pop()
                try:
                    add(pool.submit(extract_text_from_pdf, *job).result())
                except BrokenProcessPool:
                    add(make_row(*job[:2], ERROR, "a leitura do PDF encerrou o processo de forma inesperada"))
                    break
                except Exception as e:
                    add(make_row(*job[:2], ERROR, str(e)))

    rows.sort(key=lambda row: row["Título do Arquivo"].lower())
    counts = Counter(row["Status"] for row in rows)
    logger.info("--- Resumo do Processamento ---")
    logger.info(f"  {'Total encontrados:':<20}{total}")
    for status in (SUCCESS, ENCRYPTED, EMPTY, ERROR):
        logger.info(f"  {status + ':':<20}{counts[status]}")
    if counts[EMPTY] and not ocr:
        logger.info("PDFs escaneados ficam Sem texto. Para lê-los, instale o Tesseract com o idioma português.")
    return rows


def split_content(text: str) -> list[str]:
    if len(text.encode("utf-16-le", "surrogatepass")) == 2 * len(text):
        return [text[i:i + EXCEL_CELL_LIMIT] for i in range(0, len(text), EXCEL_CELL_LIMIT)] or [""]
    chunks, start, units = [], 0, 0
    for i, char in enumerate(text):
        size = 2 if ord(char) > 0xFFFF else 1
        if units + size > EXCEL_CELL_LIMIT:
            chunks.append(text[start:i])
            start, units = i, 0
        units += size
    chunks.append(text[start:])
    return chunks


def row_values(row: dict, chunks: list[str]) -> list[str]:
    details, others = [row["Detalhes"]], row["Outros Processos"]
    if len(others) > EXCEL_CELL_LIMIT:
        kept = others[:EXCEL_CELL_LIMIT].rsplit("; ", 1)[0]
        omitted = others.count(";") - kept.count(";")
        details.append(f"Outros Processos cortado: {omitted} números omitidos pelo limite do Excel.")
        others = kept
    if len(chunks) > 1:
        details.append(f"Conteúdo dividido em {len(chunks)} colunas ({len(row['Conteúdo'])} caracteres).")
    details = " ".join(filter(None, details))
    return [row["Título do Arquivo"], row["Número do Processo"], others, row["Status"], details, *chunks]


def export_to_excel(rows: list[dict], output_path: Path) -> Path | None:
    from openpyxl import Workbook
    from openpyxl.cell import WriteOnlyCell

    tmp_path = output_path.with_name(f"{output_path.stem}_{os.getpid()}.tmp")
    try:
        chunks = [split_content(row["Conteúdo"]) for row in rows]
        workbook = Workbook(write_only=True)
        sheet = workbook.create_sheet("Dados")

        def text_cell(value: str) -> WriteOnlyCell:
            value = ILLEGAL_XML_CHARS.sub("", value)
            cell = WriteOnlyCell(sheet, value)
            cell.data_type = "s"
            if EXCEL_INJECTION.match(value):
                cell.quotePrefix = True
            return cell

        header = COLUMNS + [f"Conteúdo ({n})" for n in range(2, max(map(len, chunks)) + 1)]
        sheet.append([text_cell(value) for value in header])
        for row, parts in zip(rows, chunks):
            sheet.append([text_cell(value) for value in row_values(row, parts)])
        workbook.save(tmp_path)
        try:
            os.replace(tmp_path, output_path)
        except PermissionError:
            stamp = time.strftime("%Y%m%d_%H%M%S")
            fallback = output_path.with_name(f"{output_path.stem}_{stamp}_{os.getpid()}{output_path.suffix}")
            os.replace(tmp_path, fallback)
            logger.warning(f"{output_path.name} estava aberta no Excel. Os dados foram salvos em: {fallback}")
            return fallback
        logger.info(f"Planilha gerada em: {output_path}")
        return output_path
    except Exception as e:
        logger.exception(f"Não foi possível gravar a planilha {output_path}: {e}")
        return None
    finally:
        tmp_path.unlink(missing_ok=True)


def ocr_available() -> bool:
    default = Path(os.getenv("ProgramFiles", "C:/Program Files"), "Tesseract-OCR", "tessdata")
    if not os.getenv("TESSDATA_PREFIX") and (default / f"{OCR_LANGUAGE}.traineddata").is_file():
        os.environ["TESSDATA_PREFIX"] = str(default)
    try:
        return Path(fitz.get_tessdata(), f"{OCR_LANGUAGE}.traineddata").is_file()
    except Exception:
        return False


def main(base_dir: Path = BASE_DIR) -> int:
    input_dir, output_path = base_dir / "pdfs", base_dir / "processos_extraidos.xlsx"
    missing = [name for name, found in (("pymupdf", fitz), ("openpyxl", importlib.util.find_spec("openpyxl"))) if not found]
    if missing:
        logger.error(f"Dependência ausente: {', '.join(missing)}. Execute: pip install -r requirements.txt")
        return 1
    if not input_dir.is_dir():
        input_dir.mkdir()
        logger.warning(f"Pasta criada: {input_dir}. Coloque os PDFs nela e execute novamente.")
        return 1
    try:
        if output_path.exists():
            open(output_path, "ab").close()
    except OSError as e:
        logger.error(f"Não é possível gravar em {output_path} ({type(e).__name__}). Feche a planilha e execute novamente.")
        return 1

    start = time.perf_counter()
    threading.Thread(target=__import__, args=("openpyxl",)).start()
    ocr = ocr_available()
    if ocr:
        logger.info("Tesseract encontrado: páginas sem texto serão lidas com OCR.")
    rows = process_directory(input_dir, ocr)
    if not rows:
        logger.warning("Nenhum PDF encontrado. A planilha não foi gerada nem alterada.")
        return 1
    saved = export_to_excel(rows, output_path)
    logger.info(f"--- Finalizado. Tempo de execução: {time.perf_counter() - start:.3f}s ---")
    return 0 if saved == output_path else 1


if __name__ == "__main__":
    console_created = setup_console()
    logging.basicConfig(
        level=logging.INFO,
        format="%(asctime)s [%(levelname)s] %(message)s",
        datefmt="%Y-%m-%d %H:%M:%S",
        stream=sys.stdout,
    )
    exit_code = 1
    try:
        if sys.argv[1:]:
            logger.error("O script não aceita opções. Ele lê a pasta pdfs e grava processos_extraidos.xlsx ao lado dele.")
        else:
            exit_code = main()
    except Exception:
        logger.exception("Erro inesperado")
    finally:
        if console_created:
            wait_before_closing()
    sys.exit(exit_code)
