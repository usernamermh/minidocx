"""Small, line-oriented DOCX worker primitives for the desktop host.

The worker owns OOXML transformations so the WebView never needs to retain
Word style tables or binary DOCX payloads in its JavaScript heap.
"""

from __future__ import annotations

import json
import os
import sys
import tempfile
import zipfile
from pathlib import Path
from xml.etree import ElementTree as ET


WORD_NAMESPACE = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"

# The desktop host exchanges JSON over stdout. Windows consoles commonly use
# GBK, which cannot represent all text that is valid inside a DOCX package.
if hasattr(sys.stdout, "reconfigure"):
    sys.stdout.reconfigure(encoding="utf-8", errors="strict")


def qn(local_name: str) -> str:
    return f"{{{WORD_NAMESPACE}}}{local_name}"


def paragraph_block(paragraph: ET.Element, style_levels: dict[str, int]) -> dict:
    """Map one OOXML paragraph into the supported editor vocabulary."""
    text = "".join(node.text or "" for node in paragraph.iter(qn("t")))
    style = paragraph.find("./" + qn("pPr") + "/" + qn("pStyle"))
    style_id = style.get(qn("val"), "") if style is not None else ""
    lowered_style_id = style_id.lower().replace(" ", "")
    if "listbullet" in lowered_style_id:
        return {"kind": "list-item", "ordered": False, "text": text}
    if "listnumber" in lowered_style_id:
        return {"kind": "list-item", "ordered": True, "text": text}
    level = style_levels.get(style_id)
    if level is None and style_id.lower().startswith("heading"):
        suffix = style_id[7:].strip()
        level = int(suffix) if suffix.isdigit() else None
    elif level is None and style_id.startswith("L") and style_id[1:].isdigit():
        level = int(style_id[1:]) + 1
    return {
        "kind": "heading" if level and 1 <= level <= 6 else "paragraph",
        "level": level if level and 1 <= level <= 6 else 0,
        "text": text,
    }


def table_block(table: ET.Element) -> dict:
    rows = []
    for row in table.findall(qn("tr")):
        cells = []
        for cell in row.findall(qn("tc")):
            cells.append("\n".join("".join(node.text or "" for node in paragraph.iter(qn("t"))) for paragraph in cell.findall(qn("p"))))
        rows.append(cells)
    return {"kind": "table", "rows": rows}


def read_docx_file(source: Path) -> dict:
    """Read paragraphs, headings, and tables in document order."""
    with zipfile.ZipFile(source, "r") as archive:
        document_root = ET.fromstring(archive.read("word/document.xml"))
        styles_root = ET.fromstring(archive.read("word/styles.xml"))
    style_levels = {}
    for style in styles_root.findall(qn("style")):
        if style.get(qn("type")) != "paragraph":
            continue
        outline = style.find("./" + qn("pPr") + "/" + qn("outlineLvl"))
        if outline is None:
            continue
        value = outline.get(qn("val"))
        if value is not None and value.isdigit():
            style_levels[style.get(qn("styleId"), "")] = int(value) + 1
    body = document_root.find(qn("body"))
    if body is None:
        raise ValueError("DOCX document body is missing.")
    raw_blocks = []
    for child in body:
        if child.tag == qn("p"):
            raw_blocks.append(paragraph_block(child, style_levels))
        elif child.tag == qn("tbl"):
            raw_blocks.append(table_block(child))
    blocks = []
    for block in raw_blocks:
        if block.get("kind") == "list-item":
            if blocks and blocks[-1].get("kind") == "list" and blocks[-1].get("ordered") == block["ordered"]:
                blocks[-1]["items"].append(block["text"])
            else:
                blocks.append({"kind": "list", "ordered": block["ordered"], "items": [block["text"]]})
        else:
            blocks.append(block)
    page = {"widthMm": 210, "heightMm": 297}
    section = body.find(qn("sectPr"))
    size = section.find(qn("pgSz")) if section is not None else None
    if size is not None:
        try:
            page["widthMm"] = round(int(size.get(qn("w"), "11906")) * 25.4 / 1440, 1)
            page["heightMm"] = round(int(size.get(qn("h"), "16838")) * 25.4 / 1440, 1)
        except ValueError:
            pass
    return {"ok": True, "blocks": blocks, "page": page, "path": str(source.resolve())}


def write_docx_file(payload_file: Path, destination: Path) -> dict:
    """Write the supported editor model and atomically replace the target."""
    from docx import Document
    from docx.shared import Mm

    payload = json.loads(payload_file.read_text(encoding="utf-8"))
    document = Document()
    page = payload.get("page") if isinstance(payload.get("page"), dict) else {}
    width = max(50, min(float(page.get("widthMm", 210) or 210), 1000))
    height = max(50, min(float(page.get("heightMm", 297) or 297), 1000))
    for section in document.sections:
        section.page_width = Mm(width)
        section.page_height = Mm(height)
    for block in payload.get("blocks", []):
        if block.get("kind") == "table":
            rows = block.get("rows") or [[""]]
            column_count = max(1, max((len(row) for row in rows), default=1))
            table = document.add_table(rows=len(rows), cols=column_count)
            table.style = "Table Grid"
            for row_index, row in enumerate(rows):
                for column_index, value in enumerate(row[:column_count]):
                    table.cell(row_index, column_index).text = str(value)
            continue
        if block.get("kind") == "list":
            list_style = "List Number" if block.get("ordered") else "List Bullet"
            for item in block.get("items", []):
                document.add_paragraph(str(item), style=list_style)
            continue
        text = str(block.get("text", ""))
        if block.get("kind") == "heading":
            level = max(1, min(6, int(block.get("level", 1))))
            document.add_heading(text, level=level)
        else:
            document.add_paragraph(text, style="Normal")
    document.core_properties.title = str(payload.get("title", ""))
    destination.parent.mkdir(parents=True, exist_ok=True)
    handle, temporary_name = tempfile.mkstemp(prefix=".neon-docx-", suffix=".tmp", dir=str(destination.parent))
    os.close(handle)
    temporary_path = Path(temporary_name)
    try:
        document.save(temporary_path)
        os.replace(temporary_path, destination)
    finally:
        if temporary_path.exists():
            temporary_path.unlink()
    return {"ok": True, "saved": str(destination)}


def main() -> None:
    if len(sys.argv) == 3 and sys.argv[1] == "--read-docx":
        print(json.dumps(read_docx_file(Path(sys.argv[2])), ensure_ascii=False), flush=True)
        return
    if len(sys.argv) == 4 and sys.argv[1] == "--write-docx":
        print(json.dumps(write_docx_file(Path(sys.argv[2]), Path(sys.argv[3])), ensure_ascii=False), flush=True)
        return
    raise SystemExit("Use --read-docx SOURCE or --write-docx PAYLOAD DEST.")


if __name__ == "__main__":
    main()
