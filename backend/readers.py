from dataclasses import dataclass, field
import base64
import csv
from datetime import date, datetime
from email import policy
from email.parser import BytesParser
import html
import io
import re
from pathlib import Path
from typing import Callable
import warnings
import xml.etree.ElementTree as ET
import zipfile

import openpyxl
import pypdf
import xlrd

warnings.filterwarnings("ignore", category=UserWarning, module="openpyxl")

MIN_PDF_TEXT_CHARS = 40
MAX_VISION_IMAGES = 10
IMAGE_MIME_BY_EXT = {
    ".png": "image/png",
    ".jpg": "image/jpeg",
    ".jpeg": "image/jpeg",
    ".webp": "image/webp",
}


@dataclass
class DocumentContent:
    text: str = ""
    images: list[str] = field(default_factory=list)  # data:<mime>;base64,... URLs
    warnings: list[str] = field(default_factory=list)

    @property
    def is_empty(self) -> bool:
        return not self.text.strip() and not self.images


def fmt_cell(value: object) -> str:
    if value is None:
        return ""
    if isinstance(value, (datetime, date)):
        return value.strftime("%d-%b-%Y")
    if isinstance(value, float) and value.is_integer():
        return str(int(value))
    return re.sub(r"[\r\n\t]+", " ", str(value)).strip()


def _format_rows(rows) -> list[str]:
    lines = []
    for row in rows:
        vals = [fmt_cell(c) for c in row]
        while vals and not vals[-1]:
            vals.pop()
        if any(vals):
            lines.append("\t".join(vals))
    return lines


def _to_data_url(raw: bytes, mime: str) -> str:
    return f"data:{mime};base64,{base64.b64encode(raw).decode('ascii')}"


def _detect_image_mime(raw: bytes, fallback_ext: str = "") -> str | None:
    if raw.startswith(b"\x89PNG\r\n\x1a\n"):
        return "image/png"
    if raw.startswith(b"\xff\xd8\xff"):
        return "image/jpeg"
    if raw[:4] == b"RIFF" and raw[8:12] == b"WEBP":
        return "image/webp"
    return IMAGE_MIME_BY_EXT.get(fallback_ext.lower())


def read_xlsx(path: Path) -> DocumentContent:
    wb = openpyxl.load_workbook(path, read_only=True, data_only=True)
    try:
        sections = []
        for ws in wb.worksheets:
            # Some ERP-exported .xlsx files store a truncated <dimension> tag.
            ws.reset_dimensions()
            lines = _format_rows(ws.iter_rows(values_only=True))
            if lines:
                sections.append(f"=== Sheet: {ws.title} ===\n" + "\n".join(lines))
        return DocumentContent(text="\n\n".join(sections))
    finally:
        wb.close()


def read_xls(path: Path) -> DocumentContent:
    wb = xlrd.open_workbook(path)
    sections = []
    for ws in wb.sheets():
        rows = (
            [
                xlrd.xldate_as_datetime(cell.value, wb.datemode)
                if cell.ctype == xlrd.XL_CELL_DATE
                else cell.value
                for cell in ws.row(r)
            ]
            for r in range(ws.nrows)
        )
        lines = _format_rows(rows)
        if lines:
            sections.append(f"=== Sheet: {ws.name} ===\n" + "\n".join(lines))
    return DocumentContent(text="\n\n".join(sections))


def read_csv(path: Path) -> DocumentContent:
    raw = path.read_text(encoding="utf-8-sig", errors="replace")
    delim = "\t" if path.suffix.lower() == ".tsv" else ","
    if delim == ",":
        try:
            delim = csv.Sniffer().sniff(raw[:4096], delimiters=",\t;|").delimiter
        except csv.Error:
            delim = ","
    lines = _format_rows(csv.reader(io.StringIO(raw), delimiter=delim))
    return DocumentContent(text="\n".join(lines))


def read_text(path: Path) -> DocumentContent:
    return DocumentContent(text=path.read_text(encoding="utf-8-sig", errors="replace").strip())


def read_docx(path: Path) -> DocumentContent:
    # Stdlib XML reader avoids adding python-docx; covers paragraphs and tables in document order.
    ns = {"w": "http://schemas.openxmlformats.org/wordprocessingml/2006/main"}
    with zipfile.ZipFile(path) as zf:
        if "word/document.xml" not in zf.namelist():
            return DocumentContent(warnings=["docx_missing_document_xml"])
        root = ET.fromstring(zf.read("word/document.xml"))

    body = root.find("w:body", ns)
    if body is None:
        return DocumentContent()

    lines: list[str] = []
    for child in body:
        tag = child.tag.rsplit("}", 1)[-1]
        if tag == "p":
            txt = "".join(t.text or "" for t in child.findall(".//w:t", ns)).strip()
            if txt:
                lines.append(txt)
        elif tag == "tbl":
            for tr in child.findall("w:tr", ns):
                cells = [
                    re.sub(r"\s+", " ", "".join(t.text or "" for t in tc.findall(".//w:t", ns))).strip()
                    for tc in tr.findall("w:tc", ns)
                ]
                if any(cells):
                    lines.append("\t".join(cells))
    return DocumentContent(text="\n".join(lines))


def _strip_html(raw: str) -> str:
    cleaned = re.sub(r"(?is)<(script|style).*?>.*?</\1>", " ", raw)
    cleaned = re.sub(r"(?i)<(br|p|div|tr|li)[^>]*>", "\n", cleaned)
    cleaned = re.sub(r"(?i)</t[dh]>", "\t", cleaned)
    cleaned = re.sub(r"<[^>]+>", " ", cleaned)
    cleaned = html.unescape(cleaned)
    return "\n".join(re.sub(r"[ \f\v]+", " ", ln).strip() for ln in cleaned.splitlines() if ln.strip())


def read_eml(path: Path) -> DocumentContent:
    msg = BytesParser(policy=policy.default).parsebytes(path.read_bytes())
    parts: list[str] = []
    if msg.get("subject"):
        parts.append(f"Subject: {msg['subject']}")
    if msg.get("date"):
        parts.append(f"Date: {msg['date']}")

    plain_chunks: list[str] = []
    html_chunks: list[str] = []
    images: list[str] = []
    notes: list[str] = []

    for part in msg.walk():
        if part.is_multipart():
            continue
        ctype = part.get_content_type()
        disp = (part.get_content_disposition() or "").lower()
        fname = part.get_filename()
        if disp == "attachment" and fname:
            payload = part.get_payload(decode=True) or b""
            mime = _detect_image_mime(payload, Path(fname).suffix)
            if mime and len(images) < MAX_VISION_IMAGES:
                images.append(_to_data_url(payload, mime))
            else:
                notes.append(f"eml_attachment_not_expanded:{fname}")
            continue
        if ctype == "text/plain":
            plain_chunks.append(part.get_content())
        elif ctype == "text/html":
            html_chunks.append(_strip_html(part.get_content()))

    body = "\n\n".join(plain_chunks) if plain_chunks else "\n\n".join(html_chunks)
    if body.strip():
        parts.append(body.strip())
    return DocumentContent(text="\n".join(parts), images=images, warnings=notes)


def read_pdf(path: Path) -> DocumentContent:
    reader = pypdf.PdfReader(path)
    pages: list[str] = []
    for i, page in enumerate(reader.pages, 1):
        text = (page.extract_text() or "").strip()
        if text:
            pages.append(f"=== Page {i} ===\n{text}")
    combined = "\n\n".join(pages)
    if len(combined.strip()) >= MIN_PDF_TEXT_CHARS:
        return DocumentContent(text=combined)

    # Scanned/image-only PDF fallback: extract embedded JPEG/PNG/WEBP images for GPT Vision.
    # shortcut: uses pypdf embedded images only; add pymupdf/pdf2image if vector-only or CCITT/JBIG2 scans arrive
    images: list[str] = []
    for page in reader.pages:
        for img in getattr(page, "images", []):
            raw = getattr(img, "data", b"")
            mime = _detect_image_mime(raw, Path(getattr(img, "name", "")).suffix)
            if mime:
                images.append(_to_data_url(raw, mime))
                if len(images) >= MAX_VISION_IMAGES:
                    break
        if len(images) >= MAX_VISION_IMAGES:
            break

    notes = ["scanned_pdf_vision_fallback"] if images else ["scanned_pdf_no_extractable_images"]
    return DocumentContent(text=combined, images=images, warnings=notes)


def read_image(path: Path) -> DocumentContent:
    raw = path.read_bytes()
    mime = _detect_image_mime(raw, path.suffix)
    if not mime:
        raise ValueError(f"Unrecognized image format: {path.name}")
    return DocumentContent(images=[_to_data_url(raw, mime)])


READERS: dict[str, Callable[[Path], DocumentContent]] = {
    ".xlsx": read_xlsx,
    ".xlsm": read_xlsx,
    ".xls": read_xls,
    ".csv": read_csv,
    ".tsv": read_csv,
    ".txt": read_text,
    ".docx": read_docx,
    ".eml": read_eml,
    ".pdf": read_pdf,
    ".png": read_image,
    ".jpg": read_image,
    ".jpeg": read_image,
    ".webp": read_image,
}
SUPPORTED_EXTS = frozenset(READERS)


def read_document(path: Path) -> DocumentContent:
    reader = READERS.get(path.suffix.lower())
    if reader is None:
        raise ValueError(f"Unsupported file type: {path.suffix}")
    return reader(path)


def read_file_text(path: Path) -> str:
    return read_document(path).text
