"""Levél (.eml / .msg) -> levélszöveg (.md) + csatolmányok (almappa).

Kimenet levelenként:
    level.md        fejlécek + a levél szövege + csatolmány-lista (relatív linkekkel)
    level/          a csatolmányok eredeti fájlnévvel

A továbbított (message/rfc822) csatolmányokat a saját mappájukban bontja tovább:
level/eredeti.eml mellé level/eredeti.md és level/eredeti/ kerül.

Az .eml-hez csak a Python beépített könyvtárai kellenek. Az .msg (az Outlook saját
bináris formátuma) az extract-msg könyvtárral olvasható, amely csak akkor töltődik
be, ha tényleg .msg fájlt dolgozunk fel. Hálózati hívás nincs.
"""

import mimetypes
import re
from email import policy
from email.message import EmailMessage
from email.parser import BytesParser
from email.utils import format_datetime
from html import unescape
from html.parser import HTMLParser
from pathlib import Path

SUFFIXES = (".eml", ".msg")

# Windows-on foglalt eszköznevek — ilyen nevű fájl nem hozható létre.
WINDOWS_RESERVED = ({"CON", "PRN", "AUX", "NUL"}
                    | {f"COM{i}" for i in range(1, 10)}
                    | {f"LPT{i}" for i in range(1, 10)})
# A Windows-on tiltottak mellett a C0/C1 vezérlőkarakterek is mennek: valódi
# Outlook-fájlokban előfordul pl. \x97 (cp1252 nagykötőjel) a csatolmány nevében.
ILLEGAL_CHARS = re.compile(r"[<>:\"|?*\x00-\x1f\x7f-\x9f]")
MAX_NAME_LEN = 120

# Meddig bontsuk a beágyazott (továbbított) leveleket. 1 = csak a levél maga.
# A 3 lefedi a szokásos "továbbítom a továbbítottat" láncokat, de nem enged
# korlátlan mélységű kibontást egy rosszindulatúan összeágyazott levélből.
DEFAULT_MAX_DEPTH = 3


def sanitize_filename(name: str) -> str:
    """Csatolmány-fájlnév biztonságossá tétele.

    A levélben szereplő név nem megbízható: tartalmazhat útvonalat
    ('../../evil.exe'), Windows-on tiltott karaktert vagy foglalt eszköznevet.
    """
    if not name:
        return ""
    name = name.replace("\x00", "")
    # bármilyen útvonal-részt eldobunk, csak a fájlnév marad
    name = name.replace("\\", "/").split("/")[-1]
    name = ILLEGAL_CHARS.sub("_", name)
    name = name.strip(" .")
    if not name:
        return ""
    stem = name.split(".")[0].upper()
    if stem in WINDOWS_RESERVED:
        name = "_" + name
    if len(name) > MAX_NAME_LEN:
        head, dot, ext = name.rpartition(".")
        if dot and len(ext) <= 10:
            name = head[: MAX_NAME_LEN - len(ext) - 1] + "." + ext
        else:
            name = name[:MAX_NAME_LEN]
    return name


def unique_name(name: str, used: set) -> str:
    """Ütköző fájlnevek egyértelműsítése egy levélen belül: a.pdf, a-2.pdf, ..."""
    if name.lower() not in used:
        used.add(name.lower())
        return name
    head, dot, ext = name.rpartition(".")
    stem, suffix = (head, "." + ext) if dot else (name, "")
    i = 2
    while f"{stem}-{i}{suffix}".lower() in used:
        i += 1
    out = f"{stem}-{i}{suffix}"
    used.add(out.lower())
    return out


class _HtmlToText(HTMLParser):
    """Minimál HTML→szöveg: a script/style tartalmát eldobja, a blokk-elemeket
    sortöréssé alakítja. Csak akkor fut, ha a levélnek nincs text/plain része."""

    BLOCKS = {"p", "div", "br", "tr", "li", "h1", "h2", "h3", "h4", "h5", "h6",
              "table", "ul", "ol", "blockquote", "section", "article"}

    def __init__(self):
        super().__init__(convert_charrefs=True)
        self.parts = []
        self._skip = 0

    def handle_starttag(self, tag, attrs):
        if tag in ("script", "style"):
            self._skip += 1
        elif tag in self.BLOCKS:
            self.parts.append("\n")

    def handle_endtag(self, tag):
        if tag in ("script", "style") and self._skip:
            self._skip -= 1
        elif tag in self.BLOCKS:
            self.parts.append("\n")

    def handle_data(self, data):
        if not self._skip:
            self.parts.append(data)

    def text(self) -> str:
        out = "".join(self.parts)
        out = re.sub(r"[ \t\r\f\v]+", " ", out)
        out = re.sub(r" ?\n ?", "\n", out)
        return re.sub(r"\n{3,}", "\n\n", out).strip()


def html_to_text(html: str) -> str:
    parser = _HtmlToText()
    try:
        parser.feed(html)
        parser.close()
    except Exception:
        # sérült HTML: durva tag-strippelés végszükségben
        return re.sub(r"<[^>]+>", " ", unescape(html)).strip()
    return parser.text()


def get_body(msg) -> tuple:
    """(szöveg, forrás) — text/plain elsőbbséggel, különben HTML-ből konvertálva."""
    for pref, label in ((("plain",), "text/plain"), (("html",), "text/html")):
        try:
            part = msg.get_body(preferencelist=pref)
        except Exception:
            part = None
        if part is None:
            continue
        try:
            content = part.get_content()
        except (LookupError, UnicodeDecodeError):
            # ismeretlen vagy hibás charset — nyers bájtokból, hibatűrően
            raw = part.get_payload(decode=True) or b""
            content = raw.decode("utf-8", errors="replace")
        return (html_to_text(content) if label == "text/html" else content.strip()), label
    return "", "nincs"


def part_bytes(part):
    """Egy csatolmány nyers tartalma bájtokban."""
    if part.get_content_maintype() == "message":
        # beágyazott levél (továbbított e-mail): a teljes RFC822 forrás
        payload = part.get_payload()
        if isinstance(payload, list) and payload:
            return payload[0].as_bytes()
        return None
    return part.get_payload(decode=True)


def inner_message(part):
    """Beágyazott levél (message/rfc822) esetén a belső üzenet, különben None."""
    if part.get_content_maintype() != "message":
        return None
    payload = part.get_payload()
    return payload[0] if isinstance(payload, list) and payload else None


def save_attachments(msg, target_dir: Path) -> tuple:
    """Kimenti a csatolmányokat.

    Visszatérés: (lista, foglalt nevek). A lista elemei dict-ek:
    name, size, inner (beágyazott levél üzenetobjektuma vagy None).
    """
    saved, used, index = [], set(), 0

    for part in msg.iter_attachments():
        index += 1
        data = part_bytes(part)
        if data is None:
            continue

        name = sanitize_filename(part.get_filename() or "")
        if not name:
            ctype = part.get_content_type()
            ext = ".eml" if ctype == "message/rfc822" else (mimetypes.guess_extension(ctype) or ".bin")
            name = f"melleklet-{index}{ext}"
        name = unique_name(name, used)

        target_dir.mkdir(parents=True, exist_ok=True)
        (target_dir / name).write_bytes(data)
        saved.append({"name": name, "size": len(data), "inner": inner_message(part)})

    return saved, used


def human_size(n: int) -> str:
    size = float(n)
    for unit in ("B", "kB", "MB", "GB"):
        if size < 1024 or unit == "GB":
            return f"{size:.0f} B" if unit == "B" else f"{size:.1f} {unit}"
        size /= 1024.0
    return f"{size:.1f} GB"


def header(msg, name: str) -> str:
    value = msg.get(name)
    return " ".join(str(value).split()) if value else ""


def build_md(msg, source_name: str, saved: list, att_dirname: str, body: str, body_src: str) -> str:
    subject = header(msg, "Subject") or "(nincs tárgy)"
    lines = [f"<!-- Forrás: {source_name} -->", "", f"# {subject}", ""]

    for label, field in (("Feladó", "From"), ("Címzett", "To"), ("Másolat", "Cc"),
                         ("Dátum", "Date"), ("Message-ID", "Message-ID")):
        value = header(msg, field)
        if value:
            lines.append(f"**{label}:** {value}  ")

    if saved:
        lines += ["", f"## Csatolmányok ({len(saved)})", ""]
        for item in saved:
            link = f"{att_dirname}/{item['name']}".replace(" ", "%20")
            row = f"- [{item['name']}]({link}) — {human_size(item['size'])}"
            if item.get("md_name"):
                md_link = f"{att_dirname}/{item['md_name']}".replace(" ", "%20")
                row += f" · beágyazott levél, kibontva: [{item['md_name']}]({md_link})"
            elif item["inner"] is not None:
                row += " · beágyazott levél (nincs kibontva, ld. --max-depth)"
            lines.append(row)

    lines += ["", "---", ""]
    lines.append(body if body else f"_(nincs szöveges törzs: {body_src})_")
    return "\n".join(lines) + "\n"


def _decode(raw) -> str:
    """Bájtok szöveggé — az Outlook hol UTF-8-at, hol cp1252-t ad."""
    if isinstance(raw, str):
        return raw
    for enc in ("utf-8", "cp1252"):
        try:
            return raw.decode(enc)
        except UnicodeDecodeError:
            continue
    return raw.decode("utf-8", errors="replace")


def _one_line(value) -> str:
    """Fejlécértéket egy sorba tesz. Az Outlook a hosszú (pl. továbbított, „FW:”)
    tárgyat vagy címlistát sortöréssel adhatja vissza, amit az EmailMessage
    fejlécként nem fogad el („Header values may not contain linefeed…”)."""
    if not value:
        return ""
    return re.sub(r"\s*[\r\n]+\s*", " ", str(value)).strip()


def msg_to_email(mmsg) -> EmailMessage:
    """extract_msg Message → stdlib EmailMessage.

    Így az .msg ugyanazon a láncon megy át, mint az .eml: ugyanaz a .md, ugyanaz
    a fájlnév-fertőtlenítés, és a beágyazott Outlook-levélből message/rfc822 lesz,
    amit a --max-depth logika már ismer.
    """
    em = EmailMessage()
    for field, value in (("Subject", mmsg.subject), ("From", mmsg.sender),
                         ("To", mmsg.to), ("Cc", mmsg.cc),
                         ("Message-ID", mmsg.messageId)):
        value = _one_line(value)
        if value:
            em[field] = value
    # A mentett vázlatokban nincs dátum — ilyenkor a fejlécet is kihagyjuk.
    if getattr(mmsg, "date", None):
        try:
            em["Date"] = format_datetime(mmsg.date)
        except (TypeError, ValueError):
            em["Date"] = str(mmsg.date)

    em.set_content(mmsg.body or "")
    if mmsg.htmlBody:
        em.add_alternative(_decode(mmsg.htmlBody), subtype="html")

    for att in mmsg.attachments:
        data = att.data
        if data is None:
            continue
        name = _one_line(att.getFilename() or att.longFilename or "")

        # Beágyazott Outlook-levél: a data maga egy Message objektum.
        if not isinstance(data, (bytes, bytearray)):
            if hasattr(data, "attachments"):
                em.add_attachment(msg_to_email(data),
                                  filename=name or "beagyazott-level.msg")
            continue

        ctype, _ = mimetypes.guess_type(name or "melleklet.bin")
        maintype, _, subtype = (ctype or "application/octet-stream").partition("/")
        em.add_attachment(bytes(data), maintype=maintype, subtype=subtype,
                          filename=name or None)

    return em


def read_message(path: Path) -> EmailMessage:
    """Levél beolvasása .eml vagy .msg fájlból."""
    if path.suffix.lower() == ".msg":
        try:
            import extract_msg
        except ImportError as e:
            raise RuntimeError(
                ".msg olvasásához az extract-msg könyvtár kell "
                "(pip install extract-msg)") from e
        with extract_msg.openMsg(str(path)) as mmsg:
            return msg_to_email(mmsg)

    with path.open("rb") as f:
        return BytesParser(policy=policy.default).parse(f)


def extract_message(msg, source_name: str, md_path: Path, att_dir: Path,
                    depth: int, max_depth: int) -> tuple:
    """Egy üzenet kibontása. Visszaad (csatolmány-szám, kibontott beágyazott levelek).

    A beágyazott leveleket (message/rfc822) a saját mappájukban bontja tovább,
    `max_depth` szintig: level/eredeti.eml mellé level/eredeti.md és level/eredeti/.
    """
    saved, used = save_attachments(msg, att_dir)

    # A beágyazott levelek célneveit előre lefoglaljuk, hogy a .md már
    # linkelhessen rájuk, és ne ütközzenek egy azonos nevű csatolmánnyal.
    nested = []
    if depth < max_depth:
        for item in saved:
            if item["inner"] is None:
                continue
            stem = Path(item["name"]).stem
            item["md_name"] = unique_name(stem + ".md", used)
            nested.append((item, unique_name(stem, used)))

    body, body_src = get_body(msg)
    md_path.parent.mkdir(parents=True, exist_ok=True)
    md_path.write_text(build_md(msg, source_name, saved, att_dir.name, body, body_src),
                       encoding="utf-8")

    attachments, unpacked = len(saved), 0
    for item, dirname in nested:
        sub_att, sub_nested = extract_message(
            item["inner"], item["name"], att_dir / item["md_name"], att_dir / dirname,
            depth + 1, max_depth,
        )
        attachments += sub_att
        unpacked += 1 + sub_nested

    return attachments, unpacked


def process(eml_path: Path, md_path: Path, att_dir: Path,
            max_depth: int = DEFAULT_MAX_DEPTH) -> tuple:
    """Feldolgoz egy levélfájlt. Visszaad (csatolmány-szám, kibontott beágyazott levelek)."""
    msg = read_message(eml_path)

    # Az email parser rendkívül megengedő: tetszőleges szemétből is "üzenetet"
    # csinál. Fejléc nélkül viszont ez nem levél — ilyenkor inkább hibázzunk,
    # mint hogy egy üres .md-t írjunk, amit az idempotencia utána átugrana.
    if not msg.keys():
        defects = ", ".join(type(d).__name__ for d in msg.defects)
        raise ValueError(f"nem érvényes e-mail, nincs egyetlen fejléc sem"
                         f"{' (' + defects + ')' if defects else ''}")

    return extract_message(msg, eml_path.name, md_path, att_dir, 1, max_depth)
