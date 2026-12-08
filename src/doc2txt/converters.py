"""Document and spreadsheet conversion routines for doc2txt."""

from __future__ import annotations

import contextlib
import csv
import email.parser
import email.policy
import html
import io
import logging
import posixpath
import re
import subprocess
import sys
import xml.etree.ElementTree as ET
import zipfile
from dataclasses import dataclass, field
from datetime import datetime, timezone
from pathlib import Path
from typing import Any, Literal

LEGACY_COM_EXTS = {".doc", ".dot", ".ppt", ".pps", ".pot"}

SOURCE_TEXT_EXTS = {
    ".lf",
    ".rpg",
    ".clp",
    ".java",
    ".pf",
    ".dspf",
    ".prtf",
    ".dds",
    ".icff",
    ".rpgle",
    ".sqlrpgle",
    ".sqlrpg",
    ".rpg38",
    ".rpg36",
    ".bnd",
    ".bnddir",
    ".clle",
    ".cl",
    ".cbl",
    ".cob",
    ".cblle",
    ".sqlcblle",
    ".cpy",
    ".sql",
    ".jsp",
    ".jspx",
    ".kt",
    ".kts",
    ".groovy",
    ".scala",
    ".properties",
    ".xml",
    ".xsd",
    ".xsl",
    ".xslt",
    ".wsdl",
}

_WORD_CONTENT_TYPE_REPLACEMENTS = {
    b"application/vnd.ms-word.document.macroEnabled.main+xml": (
        b"application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"
    ),
    b"application/vnd.openxmlformats-officedocument.wordprocessingml.template.main+xml": (
        b"application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"
    ),
    b"application/vnd.ms-word.template.macroEnabledTemplate.main+xml": (
        b"application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"
    ),
    b"application/vnd.ms-word.template.macroEnabled.main+xml": (
        b"application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"
    ),
}

_PPT_CONTENT_TYPE_REPLACEMENTS = {
    b"application/vnd.openxmlformats-officedocument.presentationml.slideshow.main+xml": (
        b"application/vnd.openxmlformats-officedocument.presentationml.presentation.main+xml"
    ),
    b"application/vnd.ms-powerpoint.slideshow.macroEnabled.main+xml": (
        b"application/vnd.openxmlformats-officedocument.presentationml.presentation.main+xml"
    ),
    b"application/vnd.openxmlformats-officedocument.presentationml.template.main+xml": (
        b"application/vnd.openxmlformats-officedocument.presentationml.presentation.main+xml"
    ),
    b"application/vnd.ms-powerpoint.template.macroEnabled.main+xml": (
        b"application/vnd.openxmlformats-officedocument.presentationml.presentation.main+xml"
    ),
}

_ODF_NS = {
    "office": "urn:oasis:names:tc:opendocument:xmlns:office:1.0",
    "text": "urn:oasis:names:tc:opendocument:xmlns:text:1.0",
    "table": "urn:oasis:names:tc:opendocument:xmlns:table:1.0",
    "draw": "urn:oasis:names:tc:opendocument:xmlns:drawing:1.0",
}

_INVALID_FILENAME_CHARS = re.compile(r'[<>:"/\\|?*\x00-\x1f]')


@dataclass
class ConversionResult:
    """Result of converting a single source file."""

    source: Path
    outputs: list[Path] = field(default_factory=list)
    status: Literal["ok", "skipped", "error"] = "ok"
    error: str | None = None
    deleted_original: bool = False


def _sanitize_name(name: str) -> str:
    """Sanitize a sheet or file name segment for safe Windows file paths."""
    cleaned = _INVALID_FILENAME_CHARS.sub("_", name).strip(" .")
    return cleaned or "Sheet"


def _cell_to_str(value: object) -> str:
    """Normalize a cell value to string for CSV/text output."""
    if value is None:
        return ""
    return str(value)


def _trim_empty_trailing_cells(row: list[str]) -> list[str]:
    """Remove trailing empty strings from a spreadsheet row."""
    end = len(row)
    while end > 0 and row[end - 1] == "":
        end -= 1
    return row[:end]


def _extract_odf_element_text(elem: ET.Element) -> str:
    """Extract text from an ODF paragraph or heading, handling spaces and tabs."""
    parts: list[str] = []
    if elem.text:
        parts.append(elem.text)
    for child in elem:
        tag = child.tag.split("}")[-1]
        if tag == "s":
            count = int(child.attrib.get(f"{{{_ODF_NS['text']}}}c", "1"))
            parts.append(" " * count)
        elif tag == "tab":
            parts.append("\t")
        elif tag == "line-break":
            parts.append("\n")
        else:
            parts.append(_extract_odf_element_text(child))
        if child.tail:
            parts.append(child.tail)
    return "".join(parts)


def _read_odf_content_xml(src: Path) -> ET.Element:
    """Open an OpenDocument zip archive and parse content.xml."""
    with zipfile.ZipFile(src, "r") as zf:
        if "content.xml" not in zf.namelist():
            raise ValueError(f"Missing content.xml in {src.name}")
        data = zf.read("content.xml")
    return ET.fromstring(data)


def _open_ooxml_as_stream(src: Path, replacements: dict[bytes, bytes]) -> io.BytesIO:
    """Copy an OOXML zip archive into memory while normalizing main part content types."""
    buf = io.BytesIO()
    with zipfile.ZipFile(src, "r") as zin, zipfile.ZipFile(buf, "w", zipfile.ZIP_DEFLATED) as zout:
        for item in zin.infolist():
            data = zin.read(item.filename)
            if item.filename == "[Content_Types].xml":
                for old_ct, new_ct in replacements.items():
                    data = data.replace(old_ct, new_ct)
            zout.writestr(item, data)
    buf.seek(0)
    return buf


def convert_docx(src: Path) -> str:
    """Extract paragraphs and tables in document order from Word OOXML files (.docx/.docm/.dotx/.dotm)."""
    from docx import Document
    from docx.oxml.table import CT_Tbl
    from docx.oxml.text.paragraph import CT_P
    from docx.table import Table
    from docx.text.paragraph import Paragraph

    if src.suffix.lower() in {".docm", ".dotx", ".dotm"}:
        doc = Document(_open_ooxml_as_stream(src, _WORD_CONTENT_TYPE_REPLACEMENTS))
    else:
        try:
            doc = Document(str(src))
        except ValueError:
            doc = Document(_open_ooxml_as_stream(src, _WORD_CONTENT_TYPE_REPLACEMENTS))
    lines: list[str] = []

    for child in doc.element.body.iterchildren():
        if isinstance(child, CT_P):
            text = Paragraph(child, doc).text
            lines.append(text)
        elif isinstance(child, CT_Tbl):
            table = Table(child, doc)
            for row in table.rows:
                cells = [cell.text.replace("\n", " ").strip() for cell in row.cells]
                lines.append("\t".join(cells))

    return "\n".join(lines).strip()


def convert_pptx(src: Path) -> str:
    """Extract slide text, tables, and speaker notes from PowerPoint OOXML files."""
    from pptx import Presentation

    if src.suffix.lower() in {".ppsx", ".ppsm", ".potx", ".potm"}:
        prs = Presentation(_open_ooxml_as_stream(src, _PPT_CONTENT_TYPE_REPLACEMENTS))
    else:
        try:
            prs = Presentation(str(src))
        except ValueError:
            prs = Presentation(_open_ooxml_as_stream(src, _PPT_CONTENT_TYPE_REPLACEMENTS))
    sections: list[str] = []

    for idx, slide in enumerate(prs.slides, start=1):
        slide_lines: list[str] = [f"--- Slide {idx} ---"]
        for shape in slide.shapes:
            if shape.has_text_frame:
                for para in shape.text_frame.paragraphs:
                    text = para.text.strip()
                    if text:
                        slide_lines.append(text)
            if shape.has_table:
                for row in shape.table.rows:
                    cells = [cell.text.replace("\n", " ").strip() for cell in row.cells]
                    slide_lines.append("\t".join(cells))

        if slide.has_notes_slide and slide.notes_slide.notes_text_frame:
            notes = slide.notes_slide.notes_text_frame.text.strip()
            if notes:
                slide_lines.append(f"[Notes]\n{notes}")

        sections.append("\n".join(slide_lines))

    return "\n\n".join(sections).strip()


def convert_odt(src: Path) -> str:
    """Extract paragraphs, headings, lists, and tables from an .odt file."""
    root = _read_odf_content_xml(src)
    body_text = root.find("office:body/office:text", _ODF_NS)
    if body_text is None:
        return ""

    lines: list[str] = []

    def walk(node: ET.Element) -> None:
        tag = node.tag.split("}")[-1]
        if tag in ("p", "h"):
            lines.append(_extract_odf_element_text(node))
            return
        if tag == "table":
            for row in node.findall("table:table-row", _ODF_NS):
                cells: list[str] = []
                for cell in row.findall("table:table-cell", _ODF_NS):
                    cell_texts = [
                        _extract_odf_element_text(p).replace("\n", " ").strip()
                        for p in cell.findall(".//text:p", _ODF_NS)
                    ]
                    cells.append(" ".join(t for t in cell_texts if t))
                lines.append("\t".join(_trim_empty_trailing_cells(cells)))
            return
        for child in node:
            walk(child)

    walk(body_text)
    return "\n".join(lines).strip()


def convert_odp(src: Path) -> str:
    """Extract slides and notes from an .odp presentation file."""
    root = _read_odf_content_xml(src)
    pres = root.find("office:body/office:presentation", _ODF_NS)
    if pres is None:
        return ""

    sections: list[str] = []
    for idx, page in enumerate(pres.findall("draw:page", _ODF_NS), start=1):
        slide_lines: list[str] = [f"--- Slide {idx} ---"]
        for p in page.findall(".//text:p", _ODF_NS):
            text = _extract_odf_element_text(p).strip()
            if text:
                slide_lines.append(text)
        sections.append("\n".join(slide_lines))

    return "\n\n".join(sections).strip()


def convert_rtf(src: Path) -> str:
    """Extract plain text from an .rtf file."""
    from striprtf.striprtf import rtf_to_text

    raw = src.read_text(encoding="utf-8", errors="replace")
    return rtf_to_text(raw).strip()


def convert_pdf(src: Path) -> str:
    """Extract text page by page from a .pdf file."""
    from pypdf import PdfReader

    reader = PdfReader(str(src))
    pages: list[str] = []
    for idx, page in enumerate(reader.pages, start=1):
        text = (page.extract_text() or "").strip()
        if text:
            pages.append(f"--- Page {idx} ---\n{text}")
    return "\n\n".join(pages).strip()


def convert_legacy_com(src: Path) -> str:
    """Extract text from legacy .doc or .ppt files using Windows Office COM via PowerShell."""
    if sys.platform != "win32":
        raise RuntimeError(f"Legacy format {src.suffix} requires Windows Office COM.")

    ext = src.suffix.lower()
    abs_path = str(src.resolve()).replace("'", "''")

    if ext in (".doc", ".dot"):
        ps_script = f"""
$ErrorActionPreference = 'Stop'
$word = $null
$doc = $null
try {{
    $word = New-Object -ComObject Word.Application
    $word.Visible = $false
    $word.DisplayAlerts = 0
    $doc = $word.Documents.Open('{abs_path}', $false, $true)
    $text = $doc.Content.Text
    [Console]::OutputEncoding = [System.Text.Encoding]::UTF8
    Write-Output $text
}} finally {{
    if ($doc -ne $null) {{ $doc.Close($false) }}
    if ($word -ne $null) {{ $word.Quit() }}
}}
"""
    elif ext in (".ppt", ".pps", ".pot"):
        ps_script = f"""
$ErrorActionPreference = 'Stop'
$ppt = $null
$pres = $null
try {{
    $ppt = New-Object -ComObject PowerPoint.Application
    $pres = $ppt.Presentations.Open('{abs_path}', $true, $false, $false)
    $out = New-Object System.Text.StringBuilder
    $idx = 1
    foreach ($slide in $pres.Slides) {{
        [void]$out.AppendLine("--- Slide $idx ---")
        foreach ($shape in $slide.Shapes) {{
            if ($shape.HasTextFrame -eq -1 -and $shape.TextFrame.HasText -eq -1) {{
                $t = $shape.TextFrame.TextRange.Text.Trim()
                if ($t) {{ [void]$out.AppendLine($t) }}
            }}
        }}
        [void]$out.AppendLine("")
        $idx++
    }}
    [Console]::OutputEncoding = [System.Text.Encoding]::UTF8
    Write-Output $out.ToString()
}} finally {{
    if ($pres -ne $null) {{ $pres.Close() }}
    if ($ppt -ne $null) {{ $ppt.Quit() }}
}}
"""
    else:
        raise ValueError(f"Unsupported legacy COM extension: {ext}")

    proc = subprocess.run(
        ["powershell", "-NoProfile", "-NonInteractive", "-Command", ps_script],
        capture_output=True,
        text=True,
        encoding="utf-8",
        errors="replace",
        timeout=120,
    )
    if proc.returncode != 0:
        err_msg = proc.stderr.strip() or proc.stdout.strip() or "Office COM automation failed"
        raise RuntimeError(
            f"Could not convert {src.name} via Office COM (is Microsoft Office installed?): {err_msg}"
        )
    return proc.stdout.replace("\r", "\n").strip()


def _html_to_text(raw_html: str | bytes) -> str:
    """Extract readable plain text from an HTML email body."""
    if isinstance(raw_html, bytes):
        text = raw_html.decode("utf-8", errors="replace")
    else:
        text = raw_html
    text = re.sub(r"(?is)<(script|style)\b[^>]*>.*?</\1>", "", text)
    text = re.sub(r"(?i)<br\s*/?>", "\n", text)
    text = re.sub(r"(?i)</(p|div|tr|li|h[1-6])>", "\n", text)
    text = re.sub(r"<[^>]+>", "", text)
    text = html.unescape(text)
    text = text.replace("\r\n", "\n").replace("\r", "\n")
    text = re.sub(r"\n{3,}", "\n\n", text)
    return text.strip()


def _decode_text_bytes(raw: bytes) -> str:
    """Decode raw bytes trying UTF-8 (with BOM), CP1254, and Latin-1."""
    decoded: str | None = None
    for encoding in ("utf-8-sig", "utf-8", "cp1254", "latin-1"):
        try:
            decoded = raw.decode(encoding)
            break
        except UnicodeDecodeError:
            continue
    if decoded is None:
        decoded = raw.decode("utf-8", errors="replace")
    return decoded.replace("\r\n", "\n").replace("\r", "\n")


def convert_source_text(src: Path) -> str:
    """Decode plain-text source and definition files to UTF-8 text."""
    return _decode_text_bytes(src.read_bytes()).rstrip()


def convert_html(src: Path) -> str:
    """Extract readable plain text from an HTML file."""
    return _html_to_text(_decode_text_bytes(src.read_bytes()))


def convert_mhtml(src: Path) -> str:
    """Extract readable text from an MHTML/MHT web archive."""
    msg = email.parser.BytesParser(policy=email.policy.default).parsebytes(src.read_bytes())
    html_parts: list[str] = []
    plain_parts: list[str] = []

    for part in msg.walk():
        if part.is_multipart():
            continue
        ctype = part.get_content_type()
        if ctype not in ("text/html", "text/plain"):
            continue
        try:
            content = part.get_content()
        except Exception:  # noqa: BLE001
            payload = part.get_payload(decode=True)
            content = _decode_text_bytes(payload) if isinstance(payload, bytes) else ""
        if not isinstance(content, str):
            continue
        if ctype == "text/html":
            extracted = _html_to_text(content)
            if extracted:
                html_parts.append(extracted)
        elif content.strip():
            plain_parts.append(content.strip())

    chosen = html_parts or plain_parts
    return "\n\n".join(chosen).strip()


def convert_epub(src: Path) -> str:
    """Extract chapter text in spine reading order from an .epub e-book."""
    with zipfile.ZipFile(src, "r") as zf:
        names = set(zf.namelist())
        ordered_paths: list[str] = []

        if "META-INF/container.xml" in names:
            try:
                container_root = ET.fromstring(zf.read("META-INF/container.xml"))
                rootfile = container_root.find(".//{*}rootfile")
                opf_path = rootfile.attrib.get("full-path", "") if rootfile is not None else ""
                if opf_path and opf_path in names:
                    opf_root = ET.fromstring(zf.read(opf_path))
                    opf_dir = posixpath.dirname(opf_path)
                    manifest: dict[str, str] = {}
                    for item in opf_root.findall(".//{*}manifest/{*}item"):
                        item_id = item.attrib.get("id")
                        href = item.attrib.get("href")
                        media = item.attrib.get("media-type", "")
                        if item_id and href and ("html" in media or href.lower().endswith((".xhtml", ".html", ".htm"))):
                            full = posixpath.normpath(posixpath.join(opf_dir, href)) if opf_dir else href
                            manifest[item_id] = full
                    for itemref in opf_root.findall(".//{*}spine/{*}itemref"):
                        idref = itemref.attrib.get("idref")
                        if idref and idref in manifest and manifest[idref] in names:
                            ordered_paths.append(manifest[idref])
            except ET.ParseError:
                ordered_paths = []

        if not ordered_paths:
            ordered_paths = sorted(
                n
                for n in names
                if not n.startswith("META-INF/")
                and n.lower().endswith((".xhtml", ".html", ".htm"))
            )

        chapters: list[str] = []
        for path in ordered_paths:
            text = _html_to_text(_decode_text_bytes(zf.read(path)))
            if text:
                chapters.append(text)
        return "\n\n".join(chapters).strip()


def _extract_email_part_text(part: Any) -> str:
    """Decode text payload from an email.message.EmailMessage part."""
    try:
        content = part.get_content()
        if isinstance(content, str):
            return content
    except Exception:  # noqa: BLE001
        pass
    payload = part.get_payload(decode=True)
    if isinstance(payload, bytes):
        return _decode_text_bytes(payload)
    return ""


def convert_eml(src: Path) -> str:
    """Extract headers, attachment names, and body from a standard .eml email."""
    msg = email.parser.BytesParser(policy=email.policy.default).parsebytes(src.read_bytes())

    headers: list[str] = []
    for label, key in (
        ("Subject", "Subject"),
        ("From", "From"),
        ("To", "To"),
        ("CC", "Cc"),
        ("Date", "Date"),
    ):
        value = msg.get(key)
        text_val = str(value).strip() if value is not None else ""
        if text_val:
            headers.append(f"{label}: {text_val}")

    att_names: list[str] = []
    for att in msg.iter_attachments():
        filename = att.get_filename()
        if filename:
            att_names.append(str(filename).strip())
    if att_names:
        headers.append(f"Attachments: {', '.join(att_names)}")

    body = ""
    plain_part = msg.get_body(preferencelist=("plain",))
    if plain_part is not None:
        body = _extract_email_part_text(plain_part).replace("\r\n", "\n").replace("\r", "\n").strip()
    if not body:
        html_part = msg.get_body(preferencelist=("html",))
        if html_part is not None:
            body = _html_to_text(_extract_email_part_text(html_part))

    parts: list[str] = []
    if headers:
        parts.append("\n".join(headers))
    if body:
        if parts:
            parts.append("---")
        parts.append(body)
    return "\n\n".join(parts).strip()


def convert_msg(src: Path) -> str:
    """Extract headers, attachments, and body from an Outlook .msg file."""
    import extract_msg

    msg = extract_msg.Message(str(src))
    try:
        headers: list[str] = []
        for label, value in (
            ("Subject", getattr(msg, "subject", None)),
            ("From", getattr(msg, "sender", None)),
            ("To", getattr(msg, "to", None)),
            ("CC", getattr(msg, "cc", None)),
            ("Date", getattr(msg, "date", None)),
        ):
            text_val = str(value).strip() if value is not None else ""
            if text_val:
                headers.append(f"{label}: {text_val}")

        attachments = getattr(msg, "attachments", None) or []
        att_names: list[str] = []
        for att in attachments:
            name = (
                getattr(att, "longFilename", None)
                or getattr(att, "shortFilename", None)
                or getattr(att, "name", None)
            )
            if name:
                att_names.append(str(name).strip())
        if att_names:
            headers.append(f"Attachments: {', '.join(att_names)}")

        raw_body = getattr(msg, "body", None)
        body = str(raw_body).replace("\r\n", "\n").replace("\r", "\n").strip() if raw_body else ""
        if not body:
            html_body = getattr(msg, "htmlBody", None)
            if html_body:
                body = _html_to_text(html_body)

        parts: list[str] = []
        if headers:
            parts.append("\n".join(headers))
        if body:
            if parts:
                parts.append("---")
            parts.append(body)
        return "\n\n".join(parts).strip()
    finally:
        msg.close()


def convert_xlsx(src: Path) -> list[tuple[str, list[list[str]]]]:
    """Extract all sheets and rows from an .xlsx or .xlsm workbook."""
    from openpyxl import load_workbook

    wb = load_workbook(filename=str(src), read_only=True, data_only=True)
    sheets: list[tuple[str, list[list[str]]]] = []
    try:
        for name in wb.sheetnames:
            ws = wb[name]
            rows: list[list[str]] = []
            for raw_row in ws.iter_rows(values_only=True):
                row = _trim_empty_trailing_cells([_cell_to_str(v) for v in raw_row])
                rows.append(row)
            while rows and not rows[-1]:
                rows.pop()
            sheets.append((name, rows))
    finally:
        wb.close()
    return sheets


def convert_xls(src: Path) -> list[tuple[str, list[list[str]]]]:
    """Extract all sheets and rows from a legacy .xls workbook."""
    import xlrd

    wb = xlrd.open_workbook(str(src))
    sheets: list[tuple[str, list[list[str]]]] = []
    for sheet in wb.sheets():
        rows: list[list[str]] = []
        for r in range(sheet.nrows):
            row = _trim_empty_trailing_cells(
                [_cell_to_str(sheet.cell_value(r, c)) for c in range(sheet.ncols)]
            )
            rows.append(row)
        while rows and not rows[-1]:
            rows.pop()
        sheets.append((sheet.name, rows))
    return sheets


def convert_ods(src: Path) -> list[tuple[str, list[list[str]]]]:
    """Extract all sheets and rows from an .ods spreadsheet."""
    root = _read_odf_content_xml(src)
    spreadsheet = root.find("office:body/office:spreadsheet", _ODF_NS)
    if spreadsheet is None:
        return []

    col_rep_attr = f"{{{_ODF_NS['table']}}}number-columns-repeated"
    row_rep_attr = f"{{{_ODF_NS['table']}}}number-rows-repeated"
    name_attr = f"{{{_ODF_NS['table']}}}name"

    sheets: list[tuple[str, list[list[str]]]] = []
    for table in spreadsheet.findall("table:table", _ODF_NS):
        sheet_name = table.attrib.get(name_attr, "Sheet")
        rows: list[list[str]] = []

        for row_elem in table.findall("table:table-row", _ODF_NS):
            row_repeat = int(row_elem.attrib.get(row_rep_attr, "1"))
            cells: list[str] = []

            for cell in row_elem:
                tag = cell.tag.split("}")[-1]
                if tag not in ("table-cell", "covered-table-cell"):
                    continue
                col_repeat = int(cell.attrib.get(col_rep_attr, "1"))
                paragraphs = [
                    _extract_odf_element_text(p) for p in cell.findall("text:p", _ODF_NS)
                ]
                cell_val = "\n".join(paragraphs)
                if cell_val == "":
                    # Cap large empty column repetitions (LibreOffice uses 1024/16384 for trailing empties).
                    cells.extend([""] * min(col_repeat, 256))
                else:
                    cells.extend([cell_val] * col_repeat)

            trimmed = _trim_empty_trailing_cells(cells)
            if not trimmed:
                # Skip huge trailing empty row blocks; keep small internal empty rows capped.
                if row_repeat <= 20:
                    rows.extend([[] for _ in range(row_repeat)])
            else:
                for _ in range(min(row_repeat, 10000)):
                    rows.append(list(trimmed))

        while rows and not rows[-1]:
            rows.pop()
        sheets.append((sheet_name, rows))

    return sheets


def convert_xlsb(src: Path) -> list[tuple[str, list[list[str]]]]:
    """Extract all sheets and rows from a binary Excel .xlsb workbook."""
    from pyxlsb import open_workbook

    sheets: list[tuple[str, list[list[str]]]] = []
    with open_workbook(str(src)) as wb:
        for name in wb.sheets:
            rows: list[list[str]] = []
            with wb.get_sheet(name) as ws:
                for raw_row in ws.rows():
                    row = _trim_empty_trailing_cells([_cell_to_str(cell.v) for cell in raw_row])
                    rows.append(row)
            while rows and not rows[-1]:
                rows.pop()
            sheets.append((name, rows))
    return sheets


def convert_tsv(src: Path) -> list[tuple[str, list[list[str]]]]:
    """Parse a tab-separated .tsv file into rows for CSV export."""
    text = _decode_text_bytes(src.read_bytes())
    rows: list[list[str]] = []
    for raw_row in csv.reader(io.StringIO(text), delimiter="\t"):
        rows.append(_trim_empty_trailing_cells(list(raw_row)))
    while rows and not rows[-1]:
        rows.pop()
    return [(src.stem, rows)]


_ASCII_STRING_RE = re.compile(rb"[\x20-\x7e]{6,200}")
_UTF16LE_STRING_RE = re.compile(rb"(?:[\x20-\x7e]\x00){6,200}")

_PE_MACHINE_NAMES = {
    0x014C: "x86 (32-bit)",
    0x8664: "x64 (AMD64)",
    0x01C4: "ARMv7",
    0xAA64: "ARM64",
    0x0200: "IA-64",
}


def _extract_pe_strings(raw: bytes, min_len: int = 6, max_items: int = 100) -> list[str]:
    """Extract readable ASCII and UTF-16LE strings from a PE binary."""
    seen: set[str] = set()
    results: list[str] = []

    def _add(candidate: str) -> None:
        cleaned = " ".join(candidate.split())
        if len(cleaned) < min_len:
            return
        # Skip repetitive filler like "AAAAAAA" or pure punctuation runs.
        if len(set(cleaned)) <= 2 or not any(ch.isalnum() for ch in cleaned):
            return
        if cleaned not in seen:
            seen.add(cleaned)
            results.append(cleaned)

    for match in _ASCII_STRING_RE.finditer(raw):
        _add(match.group(0).decode("ascii", errors="ignore"))
        if len(results) >= max_items:
            return results

    for match in _UTF16LE_STRING_RE.finditer(raw):
        _add(match.group(0).decode("utf-16le", errors="ignore"))
        if len(results) >= max_items:
            return results

    return results


def _extract_dotnet_info(src: Path) -> tuple[list[str], bool]:
    """Extract .NET assembly metadata, namespaces/types/methods, and #US strings."""
    import dnfile

    logging.getLogger("dnfile").setLevel(logging.CRITICAL)
    lines: list[str] = ["[.NET Assembly]"]
    has_user_strings = False

    dn = None
    try:
        with contextlib.redirect_stdout(io.StringIO()), contextlib.redirect_stderr(io.StringIO()):
            dn = dnfile.dnPE(str(src))
        net = getattr(dn, "net", None)
        if net is None or getattr(net, "mdtables", None) is None:
            return [], False

        mdtables = net.mdtables
        asm_table = getattr(mdtables, "Assembly", None)
        if asm_table and getattr(asm_table, "rows", None):
            row = asm_table.rows[0]
            ver = f"{row.MajorVersion}.{row.MinorVersion}.{row.BuildNumber}.{row.RevisionNumber}"
            lines.append(f"Assembly: {row.Name} (v{ver})")

        ref_table = getattr(mdtables, "AssemblyRef", None)
        if ref_table and getattr(ref_table, "rows", None):
            lines.append("")
            lines.append("[Referenced Assemblies]")
            for ref in ref_table.rows[:100]:
                ver = f"{ref.MajorVersion}.{ref.MinorVersion}.{ref.BuildNumber}.{ref.RevisionNumber}"
                lines.append(f"- {ref.Name} (v{ver})")
            if len(ref_table.rows) > 100:
                lines.append(f"... (+{len(ref_table.rows) - 100} more)")

        typedef_table = getattr(mdtables, "TypeDef", None)
        if typedef_table and getattr(typedef_table, "rows", None):
            grouped: dict[str, list[tuple[str, list[str]]]] = {}
            total_types = 0
            for td in typedef_table.rows:
                tname = str(getattr(td, "TypeName", "") or "")
                tns = str(getattr(td, "TypeNamespace", "") or "") or "(Global)"
                if not tname or tname == "<Module>" or tname.startswith("<>"):
                    continue
                methods: list[str] = []
                for m_ref in getattr(td, "MethodList", None) or []:
                    m_row = getattr(m_ref, "row", None)
                    m_name = str(getattr(m_row, "Name", "") or "") if m_row is not None else ""
                    if m_name and not m_name.startswith("<"):
                        methods.append(m_name)
                grouped.setdefault(tns, []).append((tname, methods))
                total_types += 1

            if total_types:
                lines.append("")
                lines.append("[Types & Members]")
                emitted_types = 0
                for ns, items in grouped.items():
                    if emitted_types >= 250:
                        break
                    lines.append(f"Namespace {ns}:")
                    for tname, methods in items:
                        if emitted_types >= 250:
                            break
                        if methods:
                            shown = methods[:40]
                            suffix = f", ... (+{len(methods) - 40} more)" if len(methods) > 40 else ""
                            lines.append(f"  class/type {tname}: {', '.join(shown)}{suffix}")
                        else:
                            lines.append(f"  class/type {tname}")
                        emitted_types += 1
                if total_types > 250:
                    lines.append(f"... (+{total_types - 250} more types)")

        us_heap = getattr(net, "user_strings", None)
        if us_heap is not None:
            us_size = us_heap.sizeof()
            us_seen: set[str] = set()
            us_list: list[str] = []
            idx = 1
            while idx < us_size and len(us_list) < 100:
                with contextlib.redirect_stdout(io.StringIO()), contextlib.redirect_stderr(io.StringIO()):
                    try:
                        entry = us_heap.get(idx)
                    except Exception:  # noqa: BLE001
                        entry = None
                val = getattr(entry, "value", None) if entry is not None else None
                if isinstance(val, str):
                    cleaned = " ".join(val.split())
                    if 4 <= len(cleaned) <= 200 and cleaned not in us_seen:
                        us_seen.add(cleaned)
                        us_list.append(cleaned)
                step = (
                    max(1, entry.sizeof())
                    if entry is not None and hasattr(entry, "sizeof")
                    else len(getattr(entry, "raw_data", b"")) or 1
                )
                idx += max(1, step)

            if us_list:
                has_user_strings = True
                lines.append("")
                lines.append("[.NET User Strings]")
                lines.extend(f"- {s}" for s in us_list)
    except Exception as exc:  # noqa: BLE001
        lines.append(f"(Partial .NET metadata read error: {exc})")
    finally:
        if dn is not None:
            dn.close()

    return lines, has_user_strings


def convert_dll(src: Path) -> str:
    """Extract static PE headers, version info, exports, imports, .NET types, and strings from a .dll."""
    import pefile

    try:
        pe = pefile.PE(str(src), fast_load=False)
    except pefile.PEFormatError as exc:
        raise ValueError(f"Invalid PE/DLL file: {src.name}") from exc

    sections_out: list[str] = []
    try:
        file_size = src.stat().st_size
        magic = getattr(pe.OPTIONAL_HEADER, "Magic", 0)
        pe_kind = "PE32+ (64-bit)" if magic == 0x20B else "PE32 (32-bit)"
        machine = getattr(pe.FILE_HEADER, "Machine", 0)
        arch = _PE_MACHINE_NAMES.get(machine, f"0x{machine:04X}")

        clr_dir = None
        if hasattr(pe, "OPTIONAL_HEADER") and hasattr(pe.OPTIONAL_HEADER, "DATA_DIRECTORY"):
            idx = pefile.DIRECTORY_ENTRY["IMAGE_DIRECTORY_ENTRY_COM_DESCRIPTOR"]
            if idx < len(pe.OPTIONAL_HEADER.DATA_DIRECTORY):
                clr_dir = pe.OPTIONAL_HEADER.DATA_DIRECTORY[idx]
        is_dotnet = bool(clr_dir and getattr(clr_dir, "VirtualAddress", 0))
        bin_type = ".NET Managed Assembly" if is_dotnet else "Native Windows DLL"

        ts_raw = getattr(pe.FILE_HEADER, "TimeDateStamp", 0)
        ts_str = (
            datetime.fromtimestamp(ts_raw, tz=timezone.utc).strftime("%Y-%m-%d %H:%M:%S UTC")
            if ts_raw
            else "N/A"
        )

        header_lines = [
            f"File: {src.name} ({file_size:,} bytes)",
            f"Format: {pe_kind} | Architecture: {arch}",
            f"Type: {bin_type}",
            f"Compile Timestamp: {ts_str}",
        ]
        sections_out.append("\n".join(header_lines))

        # Version Info
        version_items: list[str] = []
        for file_info in getattr(pe, "FileInfo", []) or []:
            info_entries = file_info if isinstance(file_info, list) else [file_info]
            for entry in info_entries:
                for st in getattr(entry, "StringTable", []) or []:
                    for k, v in (getattr(st, "entries", {}) or {}).items():
                        key = k.decode("utf-8", errors="replace") if isinstance(k, bytes) else str(k)
                        val = v.decode("utf-8", errors="replace") if isinstance(v, bytes) else str(v)
                        val = val.strip()
                        if val:
                            version_items.append(f"{key}: {val}")
        if version_items:
            sections_out.append("[Version Info]\n" + "\n".join(version_items))

        # Sections
        if getattr(pe, "sections", None):
            sec_lines = ["[Sections]"]
            for sec in pe.sections:
                sec_name = sec.Name.rstrip(b"\x00").decode("utf-8", errors="replace")
                entropy = sec.get_entropy()
                note = " (high entropy / possibly packed)" if entropy > 7.2 else ""
                sec_lines.append(
                    f"- {sec_name}: virtual={sec.Misc_VirtualSize:,}B, raw={sec.SizeOfRawData:,}B, "
                    f"entropy={entropy:.2f}{note}"
                )
            sections_out.append("\n".join(sec_lines))

        # .NET Metadata (if managed)
        has_dotnet_strings = False
        if is_dotnet:
            dotnet_lines, has_dotnet_strings = _extract_dotnet_info(src)
            if dotnet_lines:
                sections_out.append("\n".join(dotnet_lines))

        # Exports
        exp_dir = getattr(pe, "DIRECTORY_ENTRY_EXPORT", None)
        if exp_dir and getattr(exp_dir, "symbols", None):
            symbols = exp_dir.symbols
            exp_lines = [f"[Exported Functions] ({len(symbols)})"]
            for sym in symbols[:500]:
                name = (
                    sym.name.decode("utf-8", errors="replace")
                    if isinstance(sym.name, bytes)
                    else (sym.name or f"ordinal_{sym.ordinal}")
                )
                exp_lines.append(f"- {name} (ordinal {sym.ordinal})")
            if len(symbols) > 500:
                exp_lines.append(f"... (+{len(symbols) - 500} more)")
            sections_out.append("\n".join(exp_lines))

        # Imports
        imp_entries = getattr(pe, "DIRECTORY_ENTRY_IMPORT", None)
        if imp_entries:
            imp_lines = ["[Imported DLLs & Functions]"]
            for entry in imp_entries:
                dll_name = (
                    entry.dll.decode("utf-8", errors="replace")
                    if isinstance(entry.dll, bytes)
                    else str(entry.dll)
                )
                funcs = []
                for imp in getattr(entry, "imports", []) or []:
                    if imp.name:
                        funcs.append(
                            imp.name.decode("utf-8", errors="replace")
                            if isinstance(imp.name, bytes)
                            else str(imp.name)
                        )
                    else:
                        funcs.append(f"ordinal_{imp.ordinal}")
                shown = funcs[:60]
                suffix = f", ... (+{len(funcs) - 60} more)" if len(funcs) > 60 else ""
                imp_lines.append(f"- {dll_name}: {', '.join(shown)}{suffix}")
            sections_out.append("\n".join(imp_lines))
    finally:
        pe.close()

    if not has_dotnet_strings:
        extracted = _extract_pe_strings(src.read_bytes(), min_len=6, max_items=100)
        if extracted:
            sections_out.append("[Extracted Strings]\n" + "\n".join(f"- {s}" for s in extracted))

    return "\n\n".join(sections_out).strip()


TEXT_CONVERTERS = {
    ".docx": convert_docx,
    ".docm": convert_docx,
    ".dotx": convert_docx,
    ".dotm": convert_docx,
    ".pptx": convert_pptx,
    ".pptm": convert_pptx,
    ".ppsx": convert_pptx,
    ".ppsm": convert_pptx,
    ".potx": convert_pptx,
    ".potm": convert_pptx,
    ".odt": convert_odt,
    ".ott": convert_odt,
    ".odp": convert_odp,
    ".otp": convert_odp,
    ".rtf": convert_rtf,
    ".pdf": convert_pdf,
    ".html": convert_html,
    ".htm": convert_html,
    ".mht": convert_mhtml,
    ".mhtml": convert_mhtml,
    ".epub": convert_epub,
    ".dll": convert_dll,
    ".doc": convert_legacy_com,
    ".dot": convert_legacy_com,
    ".ppt": convert_legacy_com,
    ".pps": convert_legacy_com,
    ".pot": convert_legacy_com,
    ".msg": convert_msg,
    ".oft": convert_msg,
    ".eml": convert_eml,
    **{ext: convert_source_text for ext in SOURCE_TEXT_EXTS},
}

SHEET_CONVERTERS = {
    ".xlsx": convert_xlsx,
    ".xlsm": convert_xlsx,
    ".xltx": convert_xlsx,
    ".xltm": convert_xlsx,
    ".xls": convert_xls,
    ".xlt": convert_xls,
    ".xlsb": convert_xlsb,
    ".ods": convert_ods,
    ".ots": convert_ods,
    ".tsv": convert_tsv,
}

SUPPORTED_TEXT_EXTS = set(TEXT_CONVERTERS)
SUPPORTED_SHEET_EXTS = set(SHEET_CONVERTERS)
SUPPORTED_EXTS = SUPPORTED_TEXT_EXTS | SUPPORTED_SHEET_EXTS


def planned_output_dir(src: Path, out_dir: Path | None, base_root: Path | None = None) -> Path:
    """Determine the target directory for converted outputs of src."""
    if out_dir is None:
        return src.parent
    if base_root is not None:
        try:
            rel_parent = src.parent.relative_to(base_root)
            return out_dir / rel_parent
        except ValueError:
            pass
    return out_dir


def convert_file(
    src: Path,
    out_dir: Path | None = None,
    base_root: Path | None = None,
    skip_existing: bool = False,
    bom: bool = False,
    delete_original: bool = False,
) -> ConversionResult:
    """Convert a single document or spreadsheet to TXT or CSV file(s)."""
    ext = src.suffix.lower()
    target_dir = planned_output_dir(src, out_dir, base_root=base_root)

    try:
        result: ConversionResult
        if ext in TEXT_CONVERTERS:
            out_path = target_dir / f"{src.stem}.txt"
            if skip_existing and out_path.exists():
                return ConversionResult(source=src, outputs=[out_path], status="skipped")
            text = TEXT_CONVERTERS[ext](src)
            target_dir.mkdir(parents=True, exist_ok=True)
            out_path.write_text(text + ("\n" if text else ""), encoding="utf-8")
            result = ConversionResult(source=src, outputs=[out_path], status="ok")

        elif ext in SHEET_CONVERTERS:
            sheets = SHEET_CONVERTERS[ext](src)
            if not sheets:
                out_path = target_dir / f"{src.stem}.csv"
                if skip_existing and out_path.exists():
                    return ConversionResult(source=src, outputs=[out_path], status="skipped")
                target_dir.mkdir(parents=True, exist_ok=True)
                out_path.write_text("", encoding="utf-8-sig" if bom else "utf-8")
                result = ConversionResult(source=src, outputs=[out_path], status="ok")
            else:
                single_sheet = len(sheets) == 1
                encoding = "utf-8-sig" if bom else "utf-8"
                planned_paths: list[Path] = []
                for sheet_name, _ in sheets:
                    filename = (
                        f"{src.stem}.csv"
                        if single_sheet
                        else f"{src.stem}__{_sanitize_name(sheet_name)}.csv"
                    )
                    planned_paths.append(target_dir / filename)

                if skip_existing and all(p.exists() for p in planned_paths):
                    return ConversionResult(source=src, outputs=planned_paths, status="skipped")

                target_dir.mkdir(parents=True, exist_ok=True)
                written: list[Path] = []
                for (_, rows), out_path in zip(sheets, planned_paths):
                    if skip_existing and out_path.exists():
                        continue
                    with out_path.open("w", encoding=encoding, newline="") as fh:
                        writer = csv.writer(fh)
                        writer.writerows(rows)
                    written.append(out_path)

                if not written:
                    return ConversionResult(source=src, outputs=planned_paths, status="skipped")
                result = ConversionResult(source=src, outputs=written, status="ok")
        else:
            return ConversionResult(
                source=src, status="error", error=f"Unsupported file extension: {ext}"
            )

        if delete_original and result.status == "ok" and result.outputs and all(
            p.exists() for p in result.outputs
        ):
            src.unlink()
            result.deleted_original = True

        return result
    except Exception as exc:  # noqa: BLE001
        return ConversionResult(source=src, status="error", error=str(exc))


def convert_to_stdout_text(src: Path) -> str:
    """Convert a single document or spreadsheet directly into a UTF-8 string for stdout."""
    ext = src.suffix.lower()
    if ext in TEXT_CONVERTERS:
        return TEXT_CONVERTERS[ext](src)
    if ext in SHEET_CONVERTERS:
        sheets = SHEET_CONVERTERS[ext](src)
        if not sheets:
            return ""
        multi_sheet = len(sheets) > 1
        blocks: list[str] = []
        for sheet_name, rows in sheets:
            buf = io.StringIO()
            writer = csv.writer(buf, lineterminator="\n")
            writer.writerows(rows)
            csv_text = buf.getvalue().rstrip("\n")
            if multi_sheet:
                blocks.append(f"--- Sheet: {sheet_name} ---\n{csv_text}" if csv_text else f"--- Sheet: {sheet_name} ---")
            else:
                blocks.append(csv_text)
        return "\n\n".join(blocks).strip()
    raise ValueError(f"Unsupported file extension: {ext}")
