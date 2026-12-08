"""Automated test suite for doc2txt."""

from __future__ import annotations

import csv
import io
import json
import shutil
import subprocess
import sys
import tempfile
import unittest
import zipfile
from contextlib import redirect_stdout
from pathlib import Path
from types import SimpleNamespace
from unittest.mock import MagicMock, patch

from doc2txt import __version__
from doc2txt.cli import main as cli_main
from doc2txt.converters import (
    LEGACY_COM_EXTS,
    SHEET_CONVERTERS,
    SUPPORTED_SHEET_EXTS,
    SUPPORTED_TEXT_EXTS,
    TEXT_CONVERTERS,
    convert_dll,
    convert_msg,
)
from doc2txt.gui import build_argv_from_state


def _build_minimal_pdf(text: str) -> bytes:
    """Create a valid minimal single-page PDF containing ASCII text."""
    stream_data = f"BT\n/F1 12 Tf\n72 720 Td\n({text}) Tj\nET\n".encode("latin-1")
    objects = [
        b"1 0 obj\n<< /Type /Catalog /Pages 2 0 R >>\nendobj\n",
        b"2 0 obj\n<< /Type /Pages /Kids [3 0 R] /Count 1 >>\nendobj\n",
        (
            b"3 0 obj\n<< /Type /Page /Parent 2 0 R /MediaBox [0 0 612 792] "
            b"/Contents 4 0 R /Resources << /Font << /F1 5 0 R >> >> >>\nendobj\n"
        ),
        (
            f"4 0 obj\n<< /Length {len(stream_data)} >>\nstream\n".encode("latin-1")
            + stream_data
            + b"endstream\nendobj\n"
        ),
        b"5 0 obj\n<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica >>\nendobj\n",
    ]
    out = bytearray(b"%PDF-1.4\n")
    offsets: list[int] = [0]
    for obj in objects:
        offsets.append(len(out))
        out.extend(obj)
    xref_pos = len(out)
    out.extend(f"xref\n0 {len(objects) + 1}\n".encode("latin-1"))
    out.extend(b"0000000000 65535 f \n")
    for off in offsets[1:]:
        out.extend(f"{off:010d} 00000 n \n".encode("latin-1"))
    out.extend(
        (
            f"trailer\n<< /Size {len(objects) + 1} /Root 1 0 R >>\n"
            f"startxref\n{xref_pos}\n%%EOF\n"
        ).encode("latin-1")
    )
    return bytes(out)


def _write_odf(path: Path, content_xml: str) -> None:
    """Create a minimal valid OpenDocument zip archive."""
    with zipfile.ZipFile(path, "w", compression=zipfile.ZIP_DEFLATED) as zf:
        zf.writestr("content.xml", content_xml.encode("utf-8"))


def _create_sample_docx(path: Path) -> None:
    from docx import Document

    doc = Document()
    doc.add_paragraph("Merhaba Dünya ğüşıöçĞÜŞİÖÇ")
    table = doc.add_table(rows=2, cols=2)
    table.cell(0, 0).text = "Ad"
    table.cell(0, 1).text = "Değer"
    table.cell(1, 0).text = "Öğrenci"
    table.cell(1, 1).text = "100"
    doc.add_paragraph("Son paragraf")
    doc.save(str(path))


def _create_sample_pptx(path: Path) -> None:
    from pptx import Presentation

    prs = Presentation()
    layout = prs.slide_layouts[1]
    slide1 = prs.slides.add_slide(layout)
    slide1.shapes.title.text = "Birinci Slayt"
    slide1.placeholders[1].text = "İçerik Türkçe: şğıöç"
    slide1.notes_slide.notes_text_frame.text = "Konuşmacı notu"

    slide2 = prs.slides.add_slide(layout)
    slide2.shapes.title.text = "İkinci Slayt"
    prs.save(str(path))


def _create_sample_xlsx(path: Path, multi_sheet: bool = False) -> None:
    from openpyxl import Workbook

    wb = Workbook()
    ws1 = wb.active
    ws1.title = "Veriler"
    ws1.append(["Şehir", "Nüfus"])
    ws1.append(["İstanbul", 15000000])
    if multi_sheet:
        ws2 = wb.create_sheet("Özet")
        ws2.append(["Toplam", 15000000])
    wb.save(str(path))


def _create_sample_odt(path: Path) -> None:
    xml = """<?xml version="1.0" encoding="UTF-8"?>
<office:document-content
    xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0"
    xmlns:text="urn:oasis:names:tc:opendocument:xmlns:text:1.0"
    xmlns:table="urn:oasis:names:tc:opendocument:xmlns:table:1.0">
  <office:body>
    <office:text>
      <text:h>Başlık ODT</text:h>
      <text:p>Paragraf<text:s text:c="2"/>metni ğüşıöç</text:p>
      <table:table>
        <table:table-row>
          <table:table-cell><text:p>A1</text:p></table:table-cell>
          <table:table-cell><text:p>B1</text:p></table:table-cell>
        </table:table-row>
      </table:table>
    </office:text>
  </office:body>
</office:document-content>"""
    _write_odf(path, xml)


def _create_sample_odp(path: Path) -> None:
    xml = """<?xml version="1.0" encoding="UTF-8"?>
<office:document-content
    xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0"
    xmlns:text="urn:oasis:names:tc:opendocument:xmlns:text:1.0"
    xmlns:draw="urn:oasis:names:tc:opendocument:xmlns:drawing:1.0">
  <office:body>
    <office:presentation>
      <draw:page draw:name="page1">
        <draw:frame><draw:text-box><text:p>ODP Slayt 1</text:p></draw:text-box></draw:frame>
      </draw:page>
      <draw:page draw:name="page2">
        <draw:frame><draw:text-box><text:p>ODP Slayt 2</text:p></draw:text-box></draw:frame>
      </draw:page>
    </office:presentation>
  </office:body>
</office:document-content>"""
    _write_odf(path, xml)


def _create_sample_ods(path: Path) -> None:
    xml = """<?xml version="1.0" encoding="UTF-8"?>
<office:document-content
    xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0"
    xmlns:text="urn:oasis:names:tc:opendocument:xmlns:text:1.0"
    xmlns:table="urn:oasis:names:tc:opendocument:xmlns:table:1.0">
  <office:body>
    <office:spreadsheet>
      <table:table table:name="Tablo1">
        <table:table-row>
          <table:table-cell><text:p>Ürün</text:p></table:table-cell>
          <table:table-cell><text:p>Fiyat</text:p></table:table-cell>
          <table:table-cell table:number-columns-repeated="1024"/>
        </table:table-row>
        <table:table-row>
          <table:table-cell><text:p>Kalem</text:p></table:table-cell>
          <table:table-cell><text:p>42</text:p></table:table-cell>
        </table:table-row>
        <table:table-row table:number-rows-repeated="1000">
          <table:table-cell table:number-columns-repeated="1024"/>
        </table:table-row>
      </table:table>
    </office:spreadsheet>
  </office:body>
</office:document-content>"""
    _write_odf(path, xml)


def _create_sample_rtf(path: Path) -> None:
    rtf = r"{\rtf1\ansi Merhaba RTF Dunyasi\par Ikinci satir}"
    path.write_text(rtf, encoding="utf-8")


class Doc2TxtTests(unittest.TestCase):
    def test_single_and_mass_conversions(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            root = Path(tmp)
            sub = root / "alt_klasor"
            sub.mkdir()
            out_dir = root / "out"

            _create_sample_docx(root / "belge.docx")
            _create_sample_docx(root / "~$belge.docx")  # Lock file should be ignored
            _create_sample_pptx(root / "sunum.pptx")
            _create_sample_xlsx(root / "tek.xlsx", multi_sheet=False)
            _create_sample_xlsx(sub / "coklu.xlsx", multi_sheet=True)
            _create_sample_odt(sub / "yazi.odt")
            _create_sample_odp(sub / "slayt.odp")
            _create_sample_ods(sub / "hesap.ods")
            _create_sample_rtf(root / "not.rtf")
            (root / "dokuman.pdf").write_bytes(_build_minimal_pdf("Hello PDF World"))

            # Dry run creates no output directory
            rc_dry = cli_main([str(root), "-r", "-o", str(out_dir), "--dry-run", "-q"])
            self.assertEqual(rc_dry, 0)
            self.assertFalse(out_dir.exists())

            # Full recursive mass conversion
            rc = cli_main([str(root), "-r", "-o", str(out_dir), "-q"])
            self.assertEqual(rc, 0)

            # Verify lock file was ignored
            self.assertFalse((out_dir / "~$belge.txt").exists())

            # Verify docx
            docx_txt = (out_dir / "belge.txt").read_text(encoding="utf-8")
            self.assertIn("Merhaba Dünya ğüşıöçĞÜŞİÖÇ", docx_txt)
            self.assertIn("Öğrenci\t100", docx_txt)

            # Verify pptx
            pptx_txt = (out_dir / "sunum.txt").read_text(encoding="utf-8")
            self.assertIn("--- Slide 1 ---", pptx_txt)
            self.assertIn("Birinci Slayt", pptx_txt)
            self.assertIn("[Notes]\nKonuşmacı notu", pptx_txt)
            self.assertIn("--- Slide 2 ---", pptx_txt)

            # Verify single-sheet xlsx
            with (out_dir / "tek.csv").open("r", encoding="utf-8", newline="") as fh:
                rows = list(csv.reader(fh))
            self.assertEqual(rows, [["Şehir", "Nüfus"], ["İstanbul", "15000000"]])

            # Verify multi-sheet xlsx in subfolder
            with (out_dir / "alt_klasor" / "coklu__Veriler.csv").open(
                "r", encoding="utf-8", newline=""
            ) as fh:
                rows1 = list(csv.reader(fh))
            with (out_dir / "alt_klasor" / "coklu__Özet.csv").open(
                "r", encoding="utf-8", newline=""
            ) as fh:
                rows2 = list(csv.reader(fh))
            self.assertEqual(rows1[1], ["İstanbul", "15000000"])
            self.assertEqual(rows2, [["Toplam", "15000000"]])

            # Verify odt, odp, ods
            odt_txt = (out_dir / "alt_klasor" / "yazi.txt").read_text(encoding="utf-8")
            self.assertIn("Başlık ODT", odt_txt)
            self.assertIn("Paragraf  metni ğüşıöç", odt_txt)
            self.assertIn("A1\tB1", odt_txt)

            odp_txt = (out_dir / "alt_klasor" / "slayt.txt").read_text(encoding="utf-8")
            self.assertIn("ODP Slayt 1", odp_txt)
            self.assertIn("ODP Slayt 2", odp_txt)

            with (out_dir / "alt_klasor" / "hesap.csv").open(
                "r", encoding="utf-8", newline=""
            ) as fh:
                ods_rows = list(csv.reader(fh))
            self.assertEqual(ods_rows, [["Ürün", "Fiyat"], ["Kalem", "42"]])

            # Verify rtf and pdf
            rtf_txt = (out_dir / "not.txt").read_text(encoding="utf-8")
            self.assertIn("Merhaba RTF Dunyasi", rtf_txt)

            pdf_txt = (out_dir / "dokuman.txt").read_text(encoding="utf-8")
            self.assertIn("Hello PDF World", pdf_txt)

            # Verify --skip-existing works without overwriting
            (out_dir / "not.txt").write_text("CUSTOM", encoding="utf-8")
            rc_skip = cli_main([str(root), "-r", "-o", str(out_dir), "--skip-existing", "-q"])
            self.assertEqual(rc_skip, 0)
            self.assertEqual((out_dir / "not.txt").read_text(encoding="utf-8"), "CUSTOM")

    def test_ext_filter_and_bom(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            root = Path(tmp)
            _create_sample_xlsx(root / "data.xlsx")
            _create_sample_rtf(root / "note.rtf")

            rc = cli_main([str(root), "--ext", "xlsx", "--bom", "-q"])
            self.assertEqual(rc, 0)
            self.assertTrue((root / "data.csv").exists())
            self.assertFalse((root / "note.txt").exists())

            raw = (root / "data.csv").read_bytes()
            self.assertTrue(raw.startswith(b"\xef\xbb\xbf"))

    def test_delete_original(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            root = Path(tmp)
            docx_path = root / "belge.docx"
            xlsx_path = root / "tablo.xlsx"
            bad_docx_path = root / "bozuk.docx"

            _create_sample_docx(docx_path)
            _create_sample_xlsx(xlsx_path)
            bad_docx_path.write_text("not a valid zip/docx", encoding="utf-8")

            # Dry run must NOT delete any source files
            rc_dry = cli_main([str(root), "--dry-run", "--deleteOriginal", "-q"])
            self.assertEqual(rc_dry, 0)
            self.assertTrue(docx_path.exists())
            self.assertTrue(xlsx_path.exists())

            # Real run deletes valid sources, preserves corrupted file on failure
            rc = cli_main([str(root), "--deleteOriginal", "-q"])
            self.assertEqual(rc, 1)  # bad_docx fails
            self.assertFalse(docx_path.exists())
            self.assertFalse(xlsx_path.exists())
            self.assertTrue((root / "belge.txt").exists())
            self.assertTrue((root / "tablo.csv").exists())
            self.assertTrue(bad_docx_path.exists())
            self.assertFalse((root / "bozuk.txt").exists())

    def test_source_code_formats(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            root = Path(tmp)
            (root / "KAYIT.LF").write_bytes("A          R REC\r\nA            AD         10A\r\n".encode("utf-8"))
            (root / "ISLEM.RPG").write_bytes("C                   EVAL      X = 'ĞÜŞİÖÇ'\r\n".encode("cp1254"))
            (root / "BASLAT.CLP").write_bytes("PGM\n             CALL       PGM(ISLEM)\nENDPGM\n".encode("utf-8"))
            (root / "Main.java").write_text("public class Main {\n    // Türkçe yorum: şğü\n}\n", encoding="utf-8")

            rc = cli_main([str(root), "-q"])
            self.assertEqual(rc, 0)

            self.assertIn("R REC", (root / "KAYIT.txt").read_text(encoding="utf-8"))
            self.assertIn("ĞÜŞİÖÇ", (root / "ISLEM.txt").read_text(encoding="utf-8"))
            self.assertIn("CALL       PGM(ISLEM)", (root / "BASLAT.txt").read_text(encoding="utf-8"))
            self.assertIn("Türkçe yorum: şğü", (root / "Main.txt").read_text(encoding="utf-8"))

    def test_msg_conversion(self) -> None:
        self.assertIn(".msg", SUPPORTED_TEXT_EXTS)

        fake_msg = MagicMock()
        fake_msg.subject = "Toplantı Özeti"
        fake_msg.sender = "ali@example.com"
        fake_msg.to = "veli@example.com"
        fake_msg.cc = "ekip@example.com"
        fake_msg.date = "2026-12-08 10:00"
        fake_msg.attachments = [SimpleNamespace(longFilename="rapor.pdf", shortFilename=None, name=None)]
        fake_msg.body = "Merhaba,\r\nEkli dosyayı inceleyiniz."
        fake_msg.htmlBody = None

        with tempfile.TemporaryDirectory() as tmp:
            msg_path = Path(tmp) / "mail.msg"
            msg_path.write_bytes(b"placeholder")

            with patch("extract_msg.Message", return_value=fake_msg) as mock_cls:
                rc = cli_main([str(msg_path), "-q"])
                self.assertEqual(rc, 0)
                mock_cls.assert_called_once_with(str(msg_path.resolve()))
                fake_msg.close.assert_called_once()

            txt = (Path(tmp) / "mail.txt").read_text(encoding="utf-8")
            self.assertIn("Subject: Toplantı Özeti", txt)
            self.assertIn("From: ali@example.com", txt)
            self.assertIn("To: veli@example.com", txt)
            self.assertIn("CC: ekip@example.com", txt)
            self.assertIn("Attachments: rapor.pdf", txt)
            self.assertIn("---\n\nMerhaba,\nEkli dosyayı inceleyiniz.", txt)

            # Verify HTML fallback when plain body is empty
            fake_html_msg = MagicMock()
            fake_html_msg.subject = "HTML Mail"
            fake_html_msg.sender = "a@b.com"
            fake_html_msg.to = "c@d.com"
            fake_html_msg.cc = None
            fake_html_msg.date = None
            fake_html_msg.attachments = []
            fake_html_msg.body = ""
            fake_html_msg.htmlBody = b"<html><body><p>Selam <b>D\xc3\xbcnya</b></p></body></html>"

            with patch("extract_msg.Message", return_value=fake_html_msg):
                out_text = convert_msg(msg_path)
            fake_html_msg.close.assert_called_once()
            self.assertIn("Selam Dünya", out_text)

    def test_gui_argv_builder(self) -> None:
        with self.assertRaises(ValueError):
            build_argv_from_state("")

        argv_min = build_argv_from_state(r' "C:\Docs" ')
        self.assertEqual(argv_min, [r"C:\Docs"])

        argv_full = build_argv_from_state(
            raw_inputs=r"C:\Docs\a.docx ; C:\Docs\b.xlsx",
            output_dir=r" C:\Out ",
            recursive=True,
            skip_existing=True,
            bom=True,
            delete_original=True,
            dry_run=True,
            quiet=True,
            ext_filter="docx,xlsx",
            workers=4,
        )
        self.assertEqual(
            argv_full,
            [
                r"C:\Docs\a.docx",
                r"C:\Docs\b.xlsx",
                "-r",
                "-o",
                r"C:\Out",
                "-w",
                "4",
                "--ext",
                "docx,xlsx",
                "--skip-existing",
                "--bom",
                "--deleteOriginal",
                "--dry-run",
                "-q",
            ],
        )

    def test_cli_launches_gui_when_no_args_or_flag(self) -> None:
        with patch("doc2txt.gui.launch_gui", return_value=0) as mock_gui:
            rc_empty = cli_main([])
            self.assertEqual(rc_empty, 0)
            self.assertEqual(mock_gui.call_count, 1)

            rc_flag = cli_main(["C:\\Docs", "-r", "--gui"])
            self.assertEqual(rc_flag, 0)
            self.assertEqual(mock_gui.call_count, 2)
            passed_args = mock_gui.call_args.kwargs["initial_args"]
            self.assertEqual(passed_args.inputs, ["C:\\Docs"])
            self.assertTrue(passed_args.recursive)

        # Providing a path without --gui continues to run CLI directly
        with tempfile.TemporaryDirectory() as tmp:
            with patch("doc2txt.gui.launch_gui") as mock_gui:
                rc_cli = cli_main([tmp, "-q"])
                self.assertEqual(rc_cli, 0)
                mock_gui.assert_not_called()

    def test_cmd_entrypoints(self) -> None:
        proc = subprocess.run(
            ["cmd", "/c", "d2t", "--version"],
            capture_output=True,
            text=True,
            check=False,
        )
        self.assertEqual(proc.returncode, 0, msg=proc.stderr)
        self.assertIn(__version__, proc.stdout)

    def test_webview_bridge_exposes_no_public_non_callable_attrs(self) -> None:
        from doc2txt.gui import _WebViewBridge

        bridge = _WebViewBridge()
        bridge._window = object()
        non_callable_public = [
            name
            for name in dir(bridge)
            if not name.startswith("_") and not callable(getattr(bridge, name))
        ]
        self.assertEqual(non_callable_public, [])

    def test_extension_registry_consistency(self) -> None:
        self.assertEqual(SUPPORTED_TEXT_EXTS, set(TEXT_CONVERTERS))
        self.assertEqual(SUPPORTED_SHEET_EXTS, set(SHEET_CONVERTERS))
        self.assertTrue(LEGACY_COM_EXTS <= SUPPORTED_TEXT_EXTS)
        self.assertIn(".oft", SUPPORTED_TEXT_EXTS)

    def test_ooxml_and_odf_variant_formats(self) -> None:
        from docx import Document
        from openpyxl import Workbook
        from pptx import Presentation

        with tempfile.TemporaryDirectory() as tmp:
            root = Path(tmp)

            # .docm with macro-enabled Word content type
            docx_src = root / "base.docx"
            doc = Document()
            doc.add_paragraph("Makro Belgeleri ĞÜŞİÖÇ")
            doc.save(str(docx_src))
            docm_path = root / "makro.docm"
            with zipfile.ZipFile(docx_src, "r") as zin, zipfile.ZipFile(docm_path, "w") as zout:
                for item in zin.infolist():
                    data = zin.read(item.filename)
                    if item.filename == "[Content_Types].xml":
                        data = data.replace(
                            b"application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml",
                            b"application/vnd.ms-word.document.macroEnabled.main+xml",
                        )
                    zout.writestr(item, data)
            docx_src.unlink()

            # .ppsx with slideshow PowerPoint content type
            pptx_src = root / "base.pptx"
            prs = Presentation()
            slide = prs.slides.add_slide(prs.slide_layouts[1])
            slide.shapes.title.text = "Gösteri Başlığı"
            prs.save(str(pptx_src))
            ppsx_path = root / "gosteri.ppsx"
            with zipfile.ZipFile(pptx_src, "r") as zin, zipfile.ZipFile(ppsx_path, "w") as zout:
                for item in zin.infolist():
                    data = zin.read(item.filename)
                    if item.filename == "[Content_Types].xml":
                        data = data.replace(
                            b"application/vnd.openxmlformats-officedocument.presentationml.presentation.main+xml",
                            b"application/vnd.openxmlformats-officedocument.presentationml.slideshow.main+xml",
                        )
                    zout.writestr(item, data)
            pptx_src.unlink()

            # .xltx template
            wb = Workbook()
            ws = wb.active
            ws.append(["Kolon1", "Kolon2"])
            ws.append(["Veri", 42])
            wb.save(str(root / "sablon.xltx"))

            # .ott / .otp / .ots OpenDocument templates
            with zipfile.ZipFile(root / "yazi.ott", "w") as zf:
                zf.writestr(
                    "content.xml",
                    '<?xml version="1.0" encoding="UTF-8"?>'
                    '<office:document-content xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0" '
                    'xmlns:text="urn:oasis:names:tc:opendocument:xmlns:text:1.0">'
                    "<office:body><office:text><text:p>OTT Şablon</text:p></office:text></office:body>"
                    "</office:document-content>",
                )
            with zipfile.ZipFile(root / "sunum.otp", "w") as zf:
                zf.writestr(
                    "content.xml",
                    '<?xml version="1.0" encoding="UTF-8"?>'
                    '<office:document-content xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0" '
                    'xmlns:text="urn:oasis:names:tc:opendocument:xmlns:text:1.0" '
                    'xmlns:draw="urn:oasis:names:tc:opendocument:xmlns:drawing:1.0">'
                    "<office:body><office:presentation><draw:page><text:p>OTP Slayt</text:p></draw:page>"
                    "</office:presentation></office:body></office:document-content>",
                )
            with zipfile.ZipFile(root / "tablo.ots", "w") as zf:
                zf.writestr(
                    "content.xml",
                    '<?xml version="1.0" encoding="UTF-8"?>'
                    '<office:document-content xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0" '
                    'xmlns:text="urn:oasis:names:tc:opendocument:xmlns:text:1.0" '
                    'xmlns:table="urn:oasis:names:tc:opendocument:xmlns:table:1.0">'
                    '<office:body><office:spreadsheet><table:table table:name="Veri">'
                    "<table:table-row><table:table-cell><text:p>OTS Hücre</text:p></table:table-cell></table:table-row>"
                    "</table:table></office:spreadsheet></office:body></office:document-content>",
                )

            rc = cli_main([str(root), "-q"])
            self.assertEqual(rc, 0)
            self.assertIn("Makro Belgeleri ĞÜŞİÖÇ", (root / "makro.txt").read_text(encoding="utf-8"))
            self.assertIn("Gösteri Başlığı", (root / "gosteri.txt").read_text(encoding="utf-8"))
            self.assertIn("OTT Şablon", (root / "yazi.txt").read_text(encoding="utf-8"))
            self.assertIn("OTP Slayt", (root / "sunum.txt").read_text(encoding="utf-8"))
            self.assertIn("Kolon1,Kolon2", (root / "sablon.csv").read_text(encoding="utf-8"))
            self.assertIn("OTS Hücre", (root / "tablo.csv").read_text(encoding="utf-8"))

    def test_web_ebook_eml_tsv_and_xlsb_formats(self) -> None:
        from email.message import EmailMessage

        with tempfile.TemporaryDirectory() as tmp:
            root = Path(tmp)

            # .html
            (root / "sayfa.html").write_text(
                "<html><head><style>body{color:red}</style></head>"
                "<body><h1>Başlık</h1><p>Türkçe içerik: ğüşiöç</p></body></html>",
                encoding="utf-8",
            )

            # .mhtml
            mht_msg = EmailMessage()
            mht_msg["Subject"] = "Arşiv"
            mht_msg.set_content("<html><body><p>MHTML Satırı</p></body></html>", subtype="html", charset="utf-8")
            (root / "arsiv.mhtml").write_bytes(mht_msg.as_bytes())

            # .epub
            with zipfile.ZipFile(root / "kitap.epub", "w") as zf:
                zf.writestr(
                    "META-INF/container.xml",
                    '<?xml version="1.0"?>'
                    '<container version="1.0" xmlns="urn:oasis:names:tc:opendocument:xmlns:container">'
                    '<rootfiles><rootfile full-path="OEBPS/content.opf" '
                    'media-type="application/oebps-package+xml"/></rootfiles></container>',
                )
                zf.writestr(
                    "OEBPS/content.opf",
                    '<?xml version="1.0" encoding="utf-8"?>'
                    '<package xmlns="http://www.idpf.org/2007/opf" version="2.0">'
                    '<manifest><item id="c1" href="ch1.xhtml" media-type="application/xhtml+xml"/></manifest>'
                    '<spine><itemref idref="c1"/></spine></package>',
                )
                zf.writestr(
                    "OEBPS/ch1.xhtml",
                    "<html><body><h2>Bölüm 1</h2><p>EPUB Metni</p></body></html>",
                )

            # .eml (multipart with Turkish UTF-8 body + attachment)
            eml_msg = EmailMessage()
            eml_msg["Subject"] = "Rapor Gönderimi"
            eml_msg["From"] = "ayse@example.com"
            eml_msg["To"] = "fatma@example.com"
            eml_msg["Cc"] = "yonetim@example.com"
            eml_msg["Date"] = "Tue, 08 Dec 2026 12:00:00 +0300"
            eml_msg.set_content("Merhaba,\nEML gövde metni: ĞÜŞİÖÇ.", charset="utf-8")
            eml_msg.add_attachment(b"abc", maintype="application", subtype="octet-stream", filename="ek.pdf")
            (root / "iletisim.eml").write_bytes(eml_msg.as_bytes())

            # .tsv -> .csv
            (root / "liste.tsv").write_text("Ad\tŞehir\nAli\tİzmir\n", encoding="utf-8")

            rc = cli_main([str(root), "-q"])
            self.assertEqual(rc, 0)

            self.assertIn("Türkçe içerik: ğüşiöç", (root / "sayfa.txt").read_text(encoding="utf-8"))
            self.assertIn("MHTML Satırı", (root / "arsiv.txt").read_text(encoding="utf-8"))
            epub_txt = (root / "kitap.txt").read_text(encoding="utf-8")
            self.assertIn("Bölüm 1", epub_txt)
            self.assertIn("EPUB Metni", epub_txt)

            eml_txt = (root / "iletisim.txt").read_text(encoding="utf-8")
            self.assertIn("Subject: Rapor Gönderimi", eml_txt)
            self.assertIn("Attachments: ek.pdf", eml_txt)
            self.assertIn("EML gövde metni: ĞÜŞİÖÇ.", eml_txt)

            tsv_csv = (root / "liste.csv").read_text(encoding="utf-8")
            self.assertIn("Ad,Şehir", tsv_csv)
            self.assertIn("Ali,İzmir", tsv_csv)

            # .xlsb via mocked pyxlsb.open_workbook
            xlsb_path = root / "ikili.xlsb"
            xlsb_path.write_bytes(b"placeholder")
            fake_sheet = MagicMock()
            fake_sheet.__enter__.return_value = fake_sheet
            fake_sheet.rows.return_value = [
                [SimpleNamespace(v="Urun"), SimpleNamespace(v="Adet")],
                [SimpleNamespace(v="Kalem"), SimpleNamespace(v=15)],
            ]
            fake_wb = MagicMock()
            fake_wb.__enter__.return_value = fake_wb
            fake_wb.sheets = ["Stok"]
            fake_wb.get_sheet.return_value = fake_sheet

            with patch("pyxlsb.open_workbook", return_value=fake_wb):
                rc_xlsb = cli_main([str(xlsb_path), "-q"])
            self.assertEqual(rc_xlsb, 0)
            xlsb_csv = (root / "ikili.csv").read_text(encoding="utf-8")
            self.assertIn("Urun,Adet", xlsb_csv)
            self.assertIn("Kalem,15", xlsb_csv)

    def test_expanded_ibmi_and_enterprise_source_formats(self) -> None:
        samples = {
            "MUSTERI.PF": "A          R MUSTREC\r\nA            AD         30A\r\n".encode("utf-8"),
            "EKRAN.DSPF": "A          R EKRAN1\r\n".encode("utf-8"),
            "RAPOR.PRTF": "A          R BASLIK\r\n".encode("utf-8"),
            "PROGRAM.RPGLE": "dcl-s msg char(20) inz('ĞÜŞİÖÇ');\r\n".encode("cp1254"),
            "SORGU.SQLRPGLE": "EXEC SQL SELECT * FROM MUSTERI;\r\n".encode("utf-8"),
            "KURULUM.CLLE": "PGM\nCALL PGM(PROGRAM)\nENDPGM\n".encode("utf-8"),
            "HESAP.CBL": "IDENTIFICATION DIVISION.\nPROGRAM-ID. HESAP.\n".encode("utf-8"),
            "schema.sql": "SELECT 'ŞĞÜ' FROM DUAL;\n".encode("utf-8"),
            "app.properties": "app.title=Yönetim\n".encode("utf-8"),
            "config.xml": "<config><name>Türkçe</name></config>\n".encode("utf-8"),
        }
        with tempfile.TemporaryDirectory() as tmp:
            root = Path(tmp)
            for fname, data in samples.items():
                (root / fname).write_bytes(data)

            rc = cli_main([str(root), "-q"])
            self.assertEqual(rc, 0)
            self.assertIn("MUSTREC", (root / "MUSTERI.txt").read_text(encoding="utf-8"))
            self.assertIn("ĞÜŞİÖÇ", (root / "PROGRAM.txt").read_text(encoding="utf-8"))
            self.assertIn("PROGRAM-ID. HESAP.", (root / "HESAP.txt").read_text(encoding="utf-8"))
            self.assertIn("app.title=Yönetim", (root / "app.txt").read_text(encoding="utf-8"))
            self.assertIn("<name>Türkçe</name>", (root / "config.txt").read_text(encoding="utf-8"))

    def test_dll_conversion(self) -> None:
        self.assertIn(".dll", SUPPORTED_TEXT_EXTS)

        native_candidates = [
            Path(r"C:\Windows\System32\version.dll"),
            Path(sys.executable).parent / "python3.dll",
        ]
        native_src = next((p for p in native_candidates if p.exists()), None)
        self.assertIsNotNone(native_src, "No sample native Windows DLL found for testing")

        with tempfile.TemporaryDirectory() as tmp:
            root = Path(tmp)
            native_copy = root / "native_sample.dll"
            shutil.copy2(native_src, native_copy)

            rc = cli_main([str(native_copy), "-q"])
            self.assertEqual(rc, 0)
            out_txt = (root / "native_sample.txt").read_text(encoding="utf-8")
            self.assertIn("File: native_sample.dll", out_txt)
            self.assertIn("[Sections]", out_txt)
            self.assertTrue(
                "[Exported Functions]" in out_txt or "[Imported DLLs & Functions]" in out_txt,
                msg="Expected exports or imports section in native DLL output",
            )

            # Check .NET managed assembly analysis when pythonnet's Python.Runtime.dll is present
            try:
                import pythonnet

                rt_candidates = list(Path(pythonnet.__file__).parent.rglob("Python.Runtime.dll"))
            except ImportError:
                rt_candidates = []
            if rt_candidates:
                managed_copy = root / "managed_sample.dll"
                shutil.copy2(rt_candidates[0], managed_copy)
                managed_txt = convert_dll(managed_copy)
                self.assertIn("[.NET Assembly]", managed_txt)
                self.assertIn("[Types & Members]", managed_txt)

            # Corrupt/non-PE .dll returns exit code 1 cleanly without crashing
            bad_dll = root / "corrupt.dll"
            bad_dll.write_bytes(b"NOT_A_VALID_PE_FILE")
            rc_bad = cli_main([str(bad_dll), "-q"])
            self.assertEqual(rc_bad, 1)

    def test_agent_cli_flags_list_exts_stdout_and_json(self) -> None:
        from docx import Document
        from openpyxl import Workbook

        # 1. --list-exts (plain and --json)
        buf_plain = io.StringIO()
        with redirect_stdout(buf_plain):
            rc_list = cli_main(["--list-exts"])
        self.assertEqual(rc_list, 0)
        self.assertIn(".dll", buf_plain.getvalue())
        self.assertIn(".docx", buf_plain.getvalue())

        buf_json_list = io.StringIO()
        with redirect_stdout(buf_json_list):
            rc_list_json = cli_main(["--list-exts", "--json"])
        self.assertEqual(rc_list_json, 0)
        list_data = json.loads(buf_json_list.getvalue())
        self.assertIn(".dll", list_data["text"])
        self.assertIn(".xlsb", list_data["sheets"])
        self.assertIn(".docx", list_data["all"])

        with tempfile.TemporaryDirectory() as tmp:
            root = Path(tmp)
            src_dir = root / "in"
            src_dir.mkdir()

            # Single docx
            docx_path = src_dir / "rapor.docx"
            doc = Document()
            doc.add_paragraph("Stdout Test Paragrafı ĞÜŞİÖÇ")
            doc.save(str(docx_path))

            # Multi-sheet xlsx
            xlsx_path = src_dir / "tablolar.xlsx"
            wb = Workbook()
            ws1 = wb.active
            ws1.title = "Birinci"
            ws1.append(["Ad", "Değer"])
            ws1.append(["Kalem", 10])
            ws2 = wb.create_sheet("İkinci")
            ws2.append(["Kod", "Durum"])
            ws2.append(["A1", "OK"])
            wb.save(str(xlsx_path))

            # Native DLL sample
            native_src = next(
                (
                    p
                    for p in (
                        Path(r"C:\Windows\System32\version.dll"),
                        Path(sys.executable).parent / "python3.dll",
                    )
                    if p.exists()
                ),
                None,
            )
            self.assertIsNotNone(native_src)
            dll_path = src_dir / "ornek.dll"
            shutil.copy2(native_src, dll_path)

            # 2. --stdout on single .docx, single .dll, and multi-sheet .xlsx (no output files created)
            buf_docx = io.StringIO()
            with redirect_stdout(buf_docx):
                rc_docx = cli_main([str(docx_path), "--stdout"])
            self.assertEqual(rc_docx, 0)
            self.assertIn("Stdout Test Paragrafı ĞÜŞİÖÇ", buf_docx.getvalue())
            self.assertFalse((src_dir / "rapor.txt").exists())

            buf_dll = io.StringIO()
            with redirect_stdout(buf_dll):
                rc_dll = cli_main([str(dll_path), "--stdout"])
            self.assertEqual(rc_dll, 0)
            self.assertIn("File: ornek.dll", buf_dll.getvalue())
            self.assertFalse((src_dir / "ornek.txt").exists())

            buf_xlsx = io.StringIO()
            with redirect_stdout(buf_xlsx):
                rc_xlsx = cli_main([str(xlsx_path), "--stdout"])
            self.assertEqual(rc_xlsx, 0)
            xlsx_out = buf_xlsx.getvalue()
            self.assertIn("--- Sheet: Birinci ---", xlsx_out)
            self.assertIn("Kalem,10", xlsx_out)
            self.assertIn("--- Sheet: İkinci ---", xlsx_out)
            self.assertIn("A1,OK", xlsx_out)

            # --stdout combined with --deleteOriginal must error
            with self.assertRaises(SystemExit) as ctx:
                cli_main([str(docx_path), "--stdout", "--deleteOriginal"])
            self.assertNotEqual(ctx.exception.code, 0)

            # 3. --dry-run --json
            buf_dry = io.StringIO()
            with redirect_stdout(buf_dry):
                rc_dry = cli_main([str(src_dir), "--dry-run", "--json"])
            self.assertEqual(rc_dry, 0)
            dry_data = json.loads(buf_dry.getvalue())
            self.assertTrue(dry_data["dry_run"])
            self.assertEqual(dry_data["count"], 3)

            # 4. --json on batch conversion + empty folder
            out_dir = root / "out"
            buf_run = io.StringIO()
            with redirect_stdout(buf_run):
                rc_run = cli_main([str(src_dir), "-o", str(out_dir), "--json"])
            self.assertEqual(rc_run, 0)
            run_data = json.loads(buf_run.getvalue())
            self.assertEqual(run_data["status"], "ok")
            self.assertEqual(run_data["counts"]["converted"], 3)
            self.assertEqual(run_data["counts"]["failed"], 0)
            self.assertEqual(len(run_data["results"]), 3)

            empty_dir = root / "empty"
            empty_dir.mkdir()
            buf_empty = io.StringIO()
            with redirect_stdout(buf_empty):
                rc_empty = cli_main([str(empty_dir), "--json"])
            self.assertEqual(rc_empty, 0)
            empty_data = json.loads(buf_empty.getvalue())
            self.assertEqual(empty_data["status"], "ok")
            self.assertEqual(empty_data["results"], [])


if __name__ == "__main__":
    unittest.main()
