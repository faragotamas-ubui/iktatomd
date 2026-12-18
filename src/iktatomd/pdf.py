"""Szöveges PDF -> Markdown, helyben (nincs API-hívás).

Csak a PDF szövegrétegét olvassa: szkennelt, képként tárolt PDF-hez OCR kell.
Két motor:
  pymupdf4llm  címsorok a betűméretből, táblázatok Markdown-táblázatként
  pdftotext    a gépen lévő Xpdf/Poppler pdftotext, sima bekezdések, táblázatszerkezet nélkül
Alapból (engine="auto") a pymupdf4llm-et használja, ha elérhető, különben a pdftotext-et.
"""

import re
import shutil
import subprocess
from pathlib import Path

PDFTOTEXT_FALLBACK = Path(r"C:\Program Files\Git\mingw64\bin\pdftotext.exe")
MIN_CHARS_PER_PAGE = 20   # ennél kevesebb szöveg oldalanként: valószínűleg szkennelt PDF


def have_pymupdf4llm() -> bool:
    try:
        import pymupdf4llm  # noqa: F401
        return True
    except ImportError:
        return False


def find_pdftotext() -> str | None:
    found = shutil.which("pdftotext")
    if found:
        return found
    return str(PDFTOTEXT_FALLBACK) if PDFTOTEXT_FALLBACK.exists() else None


def convert_pymupdf(pdf: Path) -> tuple[str, int]:
    import pymupdf
    import pymupdf4llm
    with pymupdf.open(pdf) as doc:
        pages = doc.page_count
    # Csak a szövegréteg kell: a 2.x alapból Tesseract-OCR-t futtat a képekre
    # (logókból szemét lesz), ezt kikapcsoljuk.
    try:
        md = pymupdf4llm.to_markdown(str(pdf), use_ocr=False)
    except TypeError:   # régebbi pymupdf4llm, ahol nincs use_ocr
        md = pymupdf4llm.to_markdown(str(pdf))
    return md, pages


def reflow(page_text: str) -> str:
    """pdftotext kimenet -> bekezdések. Egy sor csak akkor fűződik az előzőhöz, ha
    kisbetűvel kezdődik (tördelt mondat folytatása); minden más sor új bekezdés.
    A csak oldalszámból álló sorokat elhagyja."""
    paras: list[str] = []
    for raw in page_text.splitlines():
        line = raw.strip()
        if not line or re.fullmatch(r"[-–\s]*\d{1,4}[-–\s]*", line):
            continue
        if paras and line[0].islower():
            # sorvégi elválasztásnál nem teszünk szóközt ("szer-" + "ződés")
            paras[-1] += line if paras[-1].endswith("-") else " " + line
        else:
            paras.append(line)
    return "\n\n".join(paras)


def convert_pdftotext(pdf: Path) -> tuple[str, int]:
    exe = find_pdftotext()
    if not exe:
        raise RuntimeError("nincs pdftotext és pymupdf4llm sem — telepítsd valamelyiket")
    result = subprocess.run(
        [exe, "-enc", "UTF-8", "-eol", "unix", str(pdf), "-"],
        capture_output=True,
    )
    if result.returncode != 0:
        raise RuntimeError(result.stderr.decode("utf-8", errors="replace").strip() or "pdftotext hiba")
    text = result.stdout.decode("utf-8", errors="replace")
    pages = text.split("\f")
    if pages and not pages[-1].strip():
        pages = pages[:-1]
    parts = []
    for i, page in enumerate(pages, 1):
        body = reflow(page)
        if body:
            parts.append(f"<!-- oldal {i} -->\n\n{body}")
    return "\n\n".join(parts) + "\n", len(pages)


def extract(pdf: Path, output: Path, engine: str, verbose: bool = True) -> str:
    if engine == "auto":
        engine = "pymupdf4llm" if have_pymupdf4llm() else "pdftotext"
    if verbose:
        print(f"Motor: {engine}")

    try:
        md, pages = convert_pymupdf(pdf) if engine == "pymupdf4llm" else convert_pdftotext(pdf)
    except RuntimeError:
        raise
    except Exception as e:   # sérült / jelszavas PDF stb.
        raise RuntimeError(f"{type(e).__name__}: {e}") from e

    chars = len(re.sub(r"\s|<!--.*?-->", "", md))
    if chars < MIN_CHARS_PER_PAGE * max(pages, 1):
        raise RuntimeError(f"alig van szövegréteg ({chars} karakter / {pages} oldal) — "
                           "valószínűleg szkennelt PDF, ehhez OCR kell")

    output.parent.mkdir(parents=True, exist_ok=True)
    output.write_text(md, encoding="utf-8")
    if verbose:
        print(f"OK: {pages} oldal, {len(md)} karakter -> {output}")
    return engine
