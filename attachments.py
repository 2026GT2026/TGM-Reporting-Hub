"""File checks and Word preview for flowcharts and meeting minutes.

Uses only the standard library, because the live deploy pulls the code and
restarts without installing new packages.
"""

import base64
import io
import posixpath
import zipfile
import xml.etree.ElementTree as ET

from markupsafe import escape

MAX_UPLOAD_BYTES = 10 * 1024 * 1024        # 10 MB per file
_MAX_UNZIPPED = 60 * 1024 * 1024           # refuse Word files that unpack far larger

ALLOWED_EXTENSIONS = (".pdf", ".docx", ".png", ".jpg", ".jpeg", ".gif", ".webp")

MAX_AUDIO_BYTES = 25 * 1024 * 1024         # 25 MB per voice recording
AUDIO_EXTENSIONS = (".mp3", ".m4a", ".mp4", ".wav", ".ogg", ".oga", ".opus", ".webm", ".aac")

DOCX_MIME = "application/vnd.openxmlformats-officedocument.wordprocessingml.document"

_W = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}"
_A = "{http://schemas.openxmlformats.org/drawingml/2006/main}"
_R = "{http://schemas.openxmlformats.org/officeDocument/2006/relationships}"


def check_upload(filename, data):
    """Return (mime, None) for a file we can store and preview, else (None, reason).
    The type is decided by the file's contents, not by what it is called."""
    name = (filename or "").lower()
    if name.endswith(".doc"):
        return None, "Old .doc files can't be previewed. Open it in Word, Save As .docx or PDF, then upload that."
    if not name.endswith(ALLOWED_EXTENSIONS):
        return None, "Only PDF, Word (.docx) and image files (PNG, JPG, GIF, WEBP) can be uploaded."
    if not data:
        return None, "That file is empty."
    if len(data) > MAX_UPLOAD_BYTES:
        return None, "That file is larger than 10 MB. Reduce its size and upload it again."

    if name.endswith(".pdf") and data.startswith(b"%PDF"):
        return "application/pdf", None
    if name.endswith(".png") and data.startswith(b"\x89PNG\r\n\x1a\n"):
        return "image/png", None
    if name.endswith((".jpg", ".jpeg")) and data.startswith(b"\xff\xd8\xff"):
        return "image/jpeg", None
    if name.endswith(".gif") and data.startswith((b"GIF87a", b"GIF89a")):
        return "image/gif", None
    if name.endswith(".webp") and data[:4] == b"RIFF" and data[8:12] == b"WEBP":
        return "image/webp", None
    if name.endswith(".docx"):
        try:
            with zipfile.ZipFile(io.BytesIO(data)) as z:
                if "word/document.xml" in z.namelist():
                    if sum(i.file_size for i in z.infolist()) > _MAX_UNZIPPED:
                        return None, "That Word file is too large to preview. Save it as PDF and upload that."
                    return DOCX_MIME, None
        except zipfile.BadZipFile:
            pass
    return None, "That file doesn't look like what its name says. Re-save it and upload it again."


def check_audio(filename, data):
    """Same idea as check_upload, for voice recordings."""
    name = (filename or "").lower()
    if not name.endswith(AUDIO_EXTENSIONS):
        return None, "Voice recordings must be MP3, M4A, WAV, OGG, OPUS, WEBM or AAC."
    if not data:
        return None, "That voice recording is empty."
    if len(data) > MAX_AUDIO_BYTES:
        return None, "That voice recording is larger than 25 MB. Make it shorter or smaller."
    if name.endswith(".webm") and data.startswith(b"\x1a\x45\xdf\xa3"):
        return "audio/webm", None
    if name.endswith((".ogg", ".oga", ".opus")) and data.startswith(b"OggS"):
        return "audio/ogg", None
    if name.endswith(".wav") and data[:4] == b"RIFF" and data[8:12] == b"WAVE":
        return "audio/wav", None
    if name.endswith((".m4a", ".mp4")) and data[4:8] == b"ftyp":
        return "audio/mp4", None
    if name.endswith(".mp3") and (data.startswith(b"ID3") or (data[0] == 0xFF and data[1:2] and data[1] & 0xE0 == 0xE0)):
        return "audio/mpeg", None
    if name.endswith(".aac") and data[0] == 0xFF and data[1:2] and data[1] & 0xF0 == 0xF0:
        return "audio/aac", None
    return None, "That recording doesn't look like what its name says. Re-save it and upload it again."


def _xml(z, name):
    raw = z.read(name)
    if b"<!DOCTYPE" in raw:
        raise ValueError("unexpected DOCTYPE")
    return ET.fromstring(raw)


def _on(props, tag):
    el = props.find(_W + tag) if props is not None else None
    return el is not None and el.get(_W + "val") not in ("0", "false", "none")


def docx_to_html(data):
    """Readable preview of a .docx: headings, paragraphs, bold/italic/underline,
    lists, tables and pictures. All text is escaped. Exact page layout and drawn
    shapes are not reproduced (download the file for that)."""
    with zipfile.ZipFile(io.BytesIO(data)) as z:
        body = _xml(z, "word/document.xml").find(_W + "body")
        images = {}
        if "word/_rels/document.xml.rels" in z.namelist():
            for rel in _xml(z, "word/_rels/document.xml.rels"):
                target = rel.get("Target", "")
                path = posixpath.normpath(posixpath.join("word", target)).lstrip("/")
                if target.startswith("/"):
                    path = target.lstrip("/")
                ext = path.rsplit(".", 1)[-1].lower()
                mime = {"png": "image/png", "jpg": "image/jpeg", "jpeg": "image/jpeg",
                        "gif": "image/gif"}.get(ext)
                if mime and path in z.namelist():
                    images[rel.get("Id")] = (mime, path)

        def run(r):
            out = []
            for child in r.iter():
                if child.tag == _W + "t":
                    out.append(str(escape(child.text or "")))
                elif child.tag == _W + "tab":
                    out.append("&emsp;")
                elif child.tag in (_W + "br", _W + "cr"):
                    out.append("<br>")
                elif child.tag == _A + "blip":
                    found = images.get(child.get(_R + "embed"))
                    if found:
                        b64 = base64.b64encode(z.read(found[1])).decode("ascii")
                        out.append(f'<img src="data:{found[0]};base64,{b64}" alt="">')
            text = "".join(out)
            props = r.find(_W + "rPr")
            for flag, tag in (("b", "strong"), ("i", "em"), ("u", "u")):
                if text and _on(props, flag):
                    text = f"<{tag}>{text}</{tag}>"
            return text

        def paragraph(p):
            inner = "".join(run(r) for r in p.iter(_W + "r"))
            props = p.find(_W + "pPr")
            style, is_list = "", False
            if props is not None:
                s = props.find(_W + "pStyle")
                style = (s.get(_W + "val", "") if s is not None else "").lower()
                is_list = props.find(_W + "numPr") is not None or style.startswith("list")
            if style == "title":
                return f"<h1>{inner}</h1>"
            if style.startswith("heading"):
                digit = style[len("heading"):]
                level = min(int(digit) + 1, 6) if digit.isdigit() else 3
                return f"<h{level}>{inner}</h{level}>"
            if is_list:
                return f'<p class="li">&bull;&nbsp; {inner}</p>'
            return f"<p>{inner or '&nbsp;'}</p>"

        def blocks(parent):
            out = []
            for el in parent:
                if el.tag == _W + "p":
                    out.append(paragraph(el))
                elif el.tag == _W + "tbl":
                    rows = []
                    for tr in el.findall(_W + "tr"):
                        cells = "".join(f"<td>{blocks(tc)}</td>" for tc in tr.findall(_W + "tc"))
                        rows.append(f"<tr>{cells}</tr>")
                    out.append(f"<table>{''.join(rows)}</table>")
                elif el.tag in (_W + "sdt", _W + "sdtContent"):
                    out.append(blocks(el))
            return "".join(out)

        content = blocks(body) if body is not None else ""

    return ("<!doctype html><meta charset='utf-8'><style>"
            "body{font-family:Segoe UI,Arial,sans-serif;color:#1C2B3A;line-height:1.55;padding:18px;margin:0;font-size:14px}"
            "p{margin:0 0 8px}.li{padding-left:20px}img{max-width:100%;height:auto}"
            "table{border-collapse:collapse;margin:10px 0;max-width:100%}td{border:1px solid #CBD5E1;padding:5px 8px;vertical-align:top}"
            "</style>" + content)
