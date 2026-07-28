import json
import tempfile
import unittest
from pathlib import Path
import subprocess
import sys

from docx import Document

from worker.docx_worker import read_docx_file, write_docx_file


class DocxEditorWorkerTests(unittest.TestCase):
    def test_reads_paragraphs_and_supported_heading_levels(self):
        with tempfile.TemporaryDirectory() as directory:
            source = Path(directory) / "source.docx"
            document = Document()
            document.add_heading("Heading", level=2)
            document.add_paragraph("Body text")
            document.save(source)

            result = read_docx_file(source)

        self.assertEqual(result["blocks"], [
            {"kind": "heading", "level": 2, "text": "Heading"},
            {"kind": "paragraph", "level": 0, "text": "Body text"},
        ])

    def test_writes_editor_blocks_as_normal_and_heading_styles(self):
        with tempfile.TemporaryDirectory() as directory:
            payload = Path(directory) / "document.json"
            destination = Path(directory) / "saved.docx"
            payload.write_text(json.dumps({"title": "Test", "blocks": [
                {"kind": "heading", "level": 1, "text": "Title"},
                {"kind": "paragraph", "level": 0, "text": "Body"},
            ]}), encoding="utf-8")

            write_docx_file(payload, destination)
            saved = Document(destination)

        self.assertEqual([paragraph.text for paragraph in saved.paragraphs], ["Title", "Body"])
        self.assertEqual([paragraph.style.name for paragraph in saved.paragraphs], ["Heading 1", "Normal"])

    def test_round_trips_requested_page_size(self):
        with tempfile.TemporaryDirectory() as directory:
            root = Path(directory)
            payload = root / "page.json"
            destination = root / "page.docx"
            payload.write_text(json.dumps({"page": {"widthMm": 148, "heightMm": 210}, "blocks": [{"kind": "paragraph", "text": "A5"}]}), encoding="utf-8")

            write_docx_file(payload, destination)
            restored = read_docx_file(destination)

        self.assertAlmostEqual(restored["page"]["widthMm"], 148, delta=1)
        self.assertAlmostEqual(restored["page"]["heightMm"], 210, delta=1)

    def test_round_trips_a_table_as_a_dedicated_block(self):
        with tempfile.TemporaryDirectory() as directory:
            source = Path(directory) / "table.docx"
            document = Document()
            document.add_paragraph("Before")
            table = document.add_table(rows=2, cols=2)
            table.cell(0, 0).text, table.cell(0, 1).text = "A", "B"
            table.cell(1, 0).text, table.cell(1, 1).text = "C", "D"
            document.add_paragraph("After")
            document.save(source)
            model = read_docx_file(source)
            payload = Path(directory) / "table.json"
            destination = Path(directory) / "saved.docx"
            payload.write_text(json.dumps({"blocks": model["blocks"]}), encoding="utf-8")
            write_docx_file(payload, destination)
            saved = Document(destination)

        self.assertEqual(model["blocks"][1], {"kind": "table", "rows": [["A", "B"], ["C", "D"]]})
        self.assertEqual([[cell.text for cell in row.cells] for row in saved.tables[0].rows], [["A", "B"], ["C", "D"]])

    def test_round_trips_bullet_and_numbered_lists(self):
        with tempfile.TemporaryDirectory() as directory:
            source = Path(directory) / "list.docx"
            document = Document()
            document.add_paragraph("One", style="List Bullet")
            document.add_paragraph("Two", style="List Bullet")
            document.add_paragraph("First", style="List Number")
            document.save(source)
            model = read_docx_file(source)
            payload = Path(directory) / "list.json"
            destination = Path(directory) / "saved.docx"
            payload.write_text(json.dumps({"blocks": model["blocks"]}), encoding="utf-8")
            write_docx_file(payload, destination)
            saved = Document(destination)

        self.assertEqual(model["blocks"], [
            {"kind": "list", "ordered": False, "items": ["One", "Two"]},
            {"kind": "list", "ordered": True, "items": ["First"]},
        ])
        self.assertEqual([paragraph.style.name for paragraph in saved.paragraphs], ["List Bullet", "List Bullet", "List Number"])

    def test_atomically_replaces_an_existing_document(self):
        with tempfile.TemporaryDirectory() as directory:
            root = Path(directory)
            payload = root / "payload.json"
            destination = root / "saved.docx"
            old = Document()
            old.add_paragraph("Old")
            old.save(destination)
            payload.write_text(json.dumps({"blocks": [{"kind": "paragraph", "text": "New"}]}), encoding="utf-8")

            write_docx_file(payload, destination)
            saved = Document(destination)

        self.assertEqual([paragraph.text for paragraph in saved.paragraphs], ["New"])

    def test_handles_two_thousand_paragraph_long_document(self):
        with tempfile.TemporaryDirectory() as directory:
            root = Path(directory)
            payload = root / "large.json"
            destination = root / "large.docx"
            blocks = []
            for index in range(2000):
                if index % 10 == 0:
                    blocks.append({"kind": "heading", "level": 2, "text": f"Section {index // 10}"})
                blocks.append({"kind": "paragraph", "text": f"Body {index}"})
            payload.write_text(json.dumps({"blocks": blocks}), encoding="utf-8")

            write_docx_file(payload, destination)
            restored = read_docx_file(destination)

        self.assertEqual(len(restored["blocks"]), len(blocks))
        self.assertEqual(sum(block["kind"] == "heading" for block in restored["blocks"]), 200)

    def test_cli_returns_utf8_json_for_non_gbk_document_text(self):
        with tempfile.TemporaryDirectory() as directory:
            source = Path(directory) / "unicode.docx"
            document = Document()
            document.add_paragraph("non-breaking\u00a0space")
            document.save(source)

            result = subprocess.run(
                [sys.executable, str(Path(__file__).with_name("docx_worker.py")), "--read-docx", str(source)],
                check=True,
                capture_output=True,
            )

        payload = json.loads(result.stdout.decode("utf-8"))
        self.assertEqual(payload["blocks"][0]["text"], "non-breaking\u00a0space")
