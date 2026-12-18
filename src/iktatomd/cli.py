"""iktatomd: Word-, PDF- és levélfájlok (.docx, .pdf, .eml, .msg) Markdownná alakítása.

Használat:
    iktatomd dokumentum.docx                 # -> dokumentum.md a fájl mellé
    iktatomd dokumentum.pdf -o kimenet.md    # megadott kimeneti fájl
    iktatomd level.eml                       # -> level.md + level/ a csatolmányokkal
    iktatomd level.msg -a                    # a levél Word- és PDF-csatolmányait is átalakítja
    iktatomd mappa                           # a mappa minden támogatott fájlja, a helyén
    iktatomd mappa kimenet -r                # alkönyvtárakkal együtt, külön kimeneti mappába

A fájl kiterjesztése dönti el, melyik átalakító fut. Minden a gépen történik,
hálózati hívás nincs. A már meglévő, nem üres .md fájlokat átugorja (--force felülírja).
"""

import argparse
import sys
from dataclasses import dataclass
from pathlib import Path

from . import __version__, docx, mail, pdf

MAIL = (".eml", ".msg")
DOCS = (".docx", ".pdf")
SUFFIXES = DOCS + MAIL


@dataclass
class Job:
    src: Path
    md: Path
    att_dir: Path | None = None   # csak levélnél: a csatolmányok mappája

    @property
    def is_mail(self) -> bool:
        return self.src.suffix.lower() in MAIL


def supported(p: Path) -> bool:
    # a Word ideiglenes zárolófájljait (~$valami.docx) kihagyjuk
    return p.is_file() and p.suffix.lower() in SUFFIXES and not p.name.startswith("~$")


def make_job(src: Path, base: Path, clashing: set) -> Job:
    """A forrásfájl kimenete a `base` mappában. Ha ugyanabban a mappában több
    forrásnak azonos a neve (level.eml és level.pdf), mindegyik level.md-t írna,
    ezért ilyenkor a kiterjesztés is a névbe kerül: level-eml.md, level-pdf.md."""
    stem = src.stem
    if (src.parent, stem.lower()) in clashing:
        stem = f"{stem}-{src.suffix.lstrip('.').lower()}"
    md = base / (stem + ".md")
    return Job(src, md, base / stem if src.suffix.lower() in MAIL else None)


def collect_jobs(inp: Path, output: str | None, recursive: bool) -> tuple[list[Job], int]:
    """(feladatok, a levelek csatolmány-mappái miatt kihagyott fájlok száma)."""
    if inp.is_file():
        if not supported(inp):
            print(f"HIBA: nem támogatott fájltípus: {inp.name} "
                  f"(támogatott: {', '.join(SUFFIXES)})", file=sys.stderr)
            sys.exit(1)
        if inp.suffix.lower() in MAIL:
            return [make_job(inp, Path(output) if output else inp.parent, set())], 0
        # Word és PDF: a kimenet .md fájl, vagy egy mappa, amelybe a .md kerül
        if output and Path(output).suffix.lower() == ".md":
            return [Job(inp, Path(output))], 0
        return [make_job(inp, Path(output) if output else inp.parent, set())], 0

    if not inp.is_dir():
        print(f"HIBA: nem fájl és nem mappa: {inp}", file=sys.stderr)
        sys.exit(1)

    it = inp.rglob("*") if recursive else inp.glob("*")
    files = sorted(p for p in it if supported(p))

    seen, clashing = set(), set()
    for f in files:
        key = (f.parent, f.stem.lower())
        if key in seen:
            clashing.add(key)
        seen.add(key)

    out_dir = Path(output) if output else None
    jobs = []
    for f in files:
        if out_dir:
            base = out_dir / (f.relative_to(inp).parent if recursive else Path())
        else:
            base = f.parent
        jobs.append(make_job(f, base, clashing))

    # A levelek csatolmányai a levél saját mappájába kerülnek, és maguk is
    # lehetnek .pdf, .docx vagy .eml fájlok. Ezeket ki kell hagyni, különben a
    # kimenet visszafolyik bemenetnek, és minden futás újabb munkát találna.
    # (A csatolmányokat az --attachments alakítja át, a levéllel együtt.)
    att_dirs = {j.att_dir.resolve() for j in jobs if j.att_dir}
    kept = [j for j in jobs if not any(p in att_dirs for p in j.src.resolve().parents)]
    return kept, len(jobs) - len(kept)


def convert_attachments(att_dir: Path, args) -> tuple[int, list[str]]:
    """A levél kimentett Word- és PDF-csatolmányainak átalakítása (a beágyazott
    levelekéit is). A .md a csatolmány mellé kerül, a teljes fájlnévvel
    (szerzodes.pdf -> szerzodes.pdf.md), így nem ütközhet más kimenettel.
    Visszaad (átalakított csatolmányok száma, a kimaradtak hibaüzenetei)."""
    ok, failed = 0, []
    if not att_dir.is_dir():
        return ok, failed
    for f in sorted(att_dir.rglob("*")):
        if not (supported(f) and f.suffix.lower() in DOCS):
            continue
        md = f.with_name(f.name + ".md")
        if not args.force and md.exists() and md.stat().st_size > 0:
            continue
        try:
            run_converter(f, md, args)
            ok += 1
        except Exception as e:
            failed.append(f"{f.name}: {e}")
    return ok, failed


def run_converter(src: Path, md: Path, args) -> None:
    if src.suffix.lower() == ".docx":
        docx.extract(src, md, verbose=False)
    else:
        pdf.extract(src, md, args.engine, verbose=False)


def convert(job: Job, args) -> tuple[str, list[str]]:
    """Egy feladat végrehajtása. Visszaad (megjegyzés a kimeneti sorhoz, a kimaradt
    csatolmányok hibaüzenetei)."""
    if not job.is_mail:
        run_converter(job.src, job.md, args)
        return "", []
    n, nested = mail.process(job.src, job.md, job.att_dir, args.max_depth)
    note = f"{n} csatolmány"
    if nested:
        note += f", {nested} beágyazott levél kibontva"
    failed = []
    if args.attachments:
        att_ok, failed = convert_attachments(job.att_dir, args)
        note += f", {att_ok} csatolmány átalakítva"
    return note, failed


def warn_attachments(failed: list[str]) -> None:
    for line in failed:
        print(f"      [!] csatolmány kimaradt: {line}")


def main() -> None:
    ap = argparse.ArgumentParser(
        prog="iktatomd",
        description="Word-, PDF- és levélfájlok (.docx, .pdf, .eml, .msg) Markdownná alakítása, helyben")
    ap.add_argument("input", type=Path, help="bemeneti fájl vagy mappa")
    ap.add_argument("output", nargs="?", default=None,
                    help="kimenet: .md fájl (egy Word- vagy PDF-fájlnál) vagy mappa "
                         "(alapból a forrás mellé)")
    ap.add_argument("-o", dest="o", default=None, help="a pozicionális kimenet aliasa")
    ap.add_argument("-r", "--recursive", action="store_true",
                    help="alkönyvtárakat is bejár (mappás módban)")
    ap.add_argument("-f", "--force", action="store_true",
                    help="a már meglévő .md fájlokat is újra elkészíti")
    ap.add_argument("-a", "--attachments", action="store_true",
                    help="a levelek Word- és PDF-csatolmányait is átalakítja")
    ap.add_argument("--max-depth", type=int, default=mail.DEFAULT_MAX_DEPTH, metavar="N",
                    help="beágyazott (továbbított) levelek kibontása N szintig "
                         f"(alapból {mail.DEFAULT_MAX_DEPTH}, 1 = csak a levél maga)")
    ap.add_argument("--engine", choices=["auto", "pymupdf4llm", "pdftotext"], default="auto",
                    help="a PDF-átalakítás motorja (alapból auto: pymupdf4llm, ha telepítve van)")
    ap.add_argument("--version", action="version", version=f"iktatomd {__version__}")
    args = ap.parse_args()

    if args.max_depth < 1:
        print("HIBA: a --max-depth legalább 1 legyen", file=sys.stderr)
        sys.exit(1)
    if not args.input.exists():
        print(f"HIBA: nem található: {args.input}", file=sys.stderr)
        sys.exit(1)
    if args.engine == "pymupdf4llm" and not pdf.have_pymupdf4llm():
        print("HIBA: a pymupdf4llm nincs telepítve (pip install pymupdf4llm)", file=sys.stderr)
        sys.exit(1)

    jobs, in_att_dirs = collect_jobs(args.input, args.output or args.o, args.recursive)
    if in_att_dirs:
        print(f"({in_att_dirs} fájl kihagyva a levelek csatolmány-mappáiból)")
    if not jobs:
        print(f"Nincs átalakítható fájl a mappában: {args.input}"
              f"{'' if args.recursive else ' (alkönyvtárakhoz: --recursive)'}")
        sys.exit(1)

    def done(j: Job) -> bool:
        return not args.force and j.md.exists() and j.md.stat().st_size > 0

    todo = [j for j in jobs if not done(j)]
    skipped = [j for j in jobs if done(j)]
    print(f"Fájl: {len(jobs)} | feldolgozandó: {len(todo)} | már kész: {len(skipped)}\n")

    ok = fail = att_fail = 0
    for i, job in enumerate(todo, 1):
        print(f"[{i}/{len(todo)}] {job.src.name} ... ", end="", flush=True)
        try:
            note, failed = convert(job, args)
            print(f"OK{' (' + note + ')' if note else ''} -> {job.md}")
            warn_attachments(failed)
            att_fail += len(failed)
            ok += 1
        except Exception as e:
            msg = str(e) if isinstance(e, RuntimeError) else f"{type(e).__name__}: {e}"
            print(f"HIBA: {msg}")
            fail += 1

    # Egy korábban már kibontott levél csatolmányait utólag is át lehet alakítani.
    if args.attachments:
        for job in skipped:
            if job.is_mail:
                att_ok, failed = convert_attachments(job.att_dir, args)
                if att_ok or failed:
                    print(f"{job.src.name}: {att_ok} csatolmány átalakítva")
                warn_attachments(failed)
                att_fail += len(failed)

    att_note = f" | {att_fail} csatolmány kimaradt" if att_fail else ""
    print(f"\nKész: {ok} sikeres, {fail} hibás, {len(skipped)} kihagyva (már kész){att_note}")
    if fail:
        sys.exit(1)


if __name__ == "__main__":
    main()
