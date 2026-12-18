"""DOCX -> Markdown: szöveg, táblázatok, korrektúra (tracked changes) és kommentek egy .md fájlba.

A szöveget a pandoc alakítja át, a kommenteket és a rájuk adott válaszokat a
program maga olvassa ki a fájlból. Követelmény: pandoc a PATH-ban.
"""

import re
import subprocess
import zipfile
from pathlib import Path
from xml.etree import ElementTree as ET

NS = {
    "w":   "http://schemas.openxmlformats.org/wordprocessingml/2006/main",
    "w14": "http://schemas.microsoft.com/office/word/2010/wordml",
    "r":   "http://schemas.openxmlformats.org/officeDocument/2006/relationships",
}


def run_pandoc(docx_path: Path) -> str:
    result = subprocess.run(
        [
            "pandoc",
            "--track-changes=all",
            "--wrap=none",
            str(docx_path),
            "-t", "markdown",
        ],
        capture_output=True,
        check=True,
    )
    return result.stdout.decode("utf-8", errors="replace")


def parse_comments(docx_path: Path) -> dict[str, dict]:
    comments: dict[str, dict] = {}

    with zipfile.ZipFile(docx_path) as z:
        if "word/comments.xml" not in z.namelist():
            return comments
        root = ET.fromstring(z.read("word/comments.xml"))

    for comment in root.findall(".//w:comment", NS):
        cid     = comment.get(f"{{{NS['w']}}}id", "")
        author  = comment.get(f"{{{NS['w']}}}author", "Ismeretlen")
        date    = comment.get(f"{{{NS['w']}}}date", "")[:10]

        texts = [t.text or "" for t in comment.findall(".//w:t", NS)]
        text  = " ".join(texts).strip()

        parent_id = comment.get(f"{{{NS['w14']}}}paraIdParent")

        comments[cid] = {
            "author":    author,
            "date":      date,
            "text":      text,
            "parent_id": parent_id,
        }

    return comments


def format_comments_section(comments: dict) -> str:
    if not comments:
        return ""

    lines = ["\n\n---\n\n## Kommentek\n"]

    top_level = {k: v for k, v in comments.items() if not v["parent_id"]}
    replies   = {k: v for k, v in comments.items() if v["parent_id"]}

    for cid, c in sorted(top_level.items(), key=lambda x: int(x[0]) if x[0].isdigit() else 0):
        lines.append(f"**[#{cid}] {c['author']}** _{c['date']}_")
        lines.append(f"> {c['text']}\n")

        for rid, r in sorted(replies.items(), key=lambda x: int(x[0]) if x[0].isdigit() else 0):
            if r["parent_id"] == cid:
                lines.append(f"  ↳ **{r['author']}** _{r['date']}_")
                lines.append(f"  > {r['text']}\n")

    return "\n".join(lines)


def annotate_tracked_changes(md: str) -> str:
    md = re.sub(r'\[([^\]]+)\]\{\.insertion\}', r'++\1++', md)
    md = re.sub(r'\[([^\]]+)\]\{\.deletion\}',  r'~~\1~~', md)
    return md


def build_header(docx_path: Path) -> str:
    return f"<!-- Forrás: {docx_path.name} -->\n\n"


def extract(docx_path: Path, output_path: Path, verbose: bool = True) -> None:
    """Egy DOCX-et markdownná alakít. Hiba esetén RuntimeError-t dob (batch-ben tovább mehet)."""
    def step(msg: str) -> None:
        if verbose:
            print(msg)

    step(f"[1/3] Pandoc konverzió: {docx_path.name}")
    try:
        md = run_pandoc(docx_path)
    except subprocess.CalledProcessError as e:
        stderr = e.stderr.decode("utf-8", errors="replace") if isinstance(e.stderr, bytes) else (e.stderr or "")
        raise RuntimeError(f"pandoc nem futott le: {stderr.strip()[:300]}") from e
    except FileNotFoundError as e:
        raise RuntimeError("pandoc nincs telepítve (nincs a PATH-ban)") from e

    md = annotate_tracked_changes(md)

    step("[2/3] Kommentek kinyerése")
    comments = parse_comments(docx_path)
    if comments:
        step(f"      {len(comments)} komment találva")
    else:
        step("      Nincsenek kommentek")

    comments_section = format_comments_section(comments)

    step("[3/3] Fájl írása")
    output_path.parent.mkdir(parents=True, exist_ok=True)
    output_path.write_text(
        build_header(docx_path) + md + comments_section,
        encoding="utf-8",
    )
    step(f"Kész: {output_path}")
