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


def paragraph_text(paragraph: ET.Element) -> str:
    """Extract visible paragraph text in document order.

    ``w:br`` and ``w:cr`` (line breaks inside one paragraph) become ``\\n``,
    ``w:tab`` becomes a tab, and the hyphen variants keep their characters, so
    intra-paragraph layout survives the read.
    """
    parts = []
    for node in paragraph.iter():
        if node.tag == qn("t"):
            parts.append(node.text or "")
        elif node.tag in (qn("br"), qn("cr")):
            parts.append("\n")
        elif node.tag == qn("tab"):
            parts.append("\t")
        elif node.tag == qn("noBreakHyphen"):
            parts.append("\u2011")
        elif node.tag == qn("softHyphen"):
            parts.append("\u00ad")
    return "".join(parts)


def paragraph_block(paragraph: ET.Element, style_levels: dict[str, int]) -> dict:
    """Map one OOXML paragraph into the supported editor vocabulary."""
    text = paragraph_text(paragraph)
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
            cells.append("\n".join(paragraph_text(paragraph) for paragraph in cell.findall(qn("p"))))
        rows.append(cells)
    block = {"kind": "table", "rows": rows}
    grid = table.find(qn("tblGrid"))
    if grid is not None and rows:
        widths = []
        for grid_col in grid.findall(qn("gridCol")):
            width = grid_col.get(qn("w"))
            if width is None or not width.isdigit():
                widths.clear()
                break
            widths.append(round(int(width) * 96 / 1440))
        if widths and len(widths) == len(rows[0]):
            block["widths"] = widths
    heights = []
    for row in table.findall(qn("tr")):
        properties = row.find(qn("trPr"))
        height = properties.find(qn("trHeight")) if properties is not None else None
        if height is None:
            heights.append(None)
            continue
        value = height.get(qn("val"))
        heights.append(round(int(value) * 96 / 1440) if value is not None and value.isdigit() else None)
    if any(h is not None for h in heights):
        block["heights"] = heights
    return block


def add_paragraph_with_breaks(container, text, style=None):
    """Add a paragraph and write embedded newlines as real Word line breaks."""
    paragraph = container.add_paragraph(style=style)
    run = paragraph.add_run()
    lines = str(text).replace("\r\n", "\n").replace("\r", "\n").split("\n")
    for index, line in enumerate(lines):
        if index > 0:
            run.add_break()
        run.add_text(line)
    return paragraph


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
    from docx.enum.table import WD_ROW_HEIGHT_RULE
    from docx.shared import Mm
    from docx.shared import Twips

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
            widths = block.get("widths") if isinstance(block.get("widths"), list) else []
            heights = block.get("heights") if isinstance(block.get("heights"), list) else []
            for column_index, width in enumerate(widths[:column_count]):
                try:
                    table.columns[column_index].width = Twips(max(1, min(20000, round(float(width) * 1440 / 96))))
                except (TypeError, ValueError):
                    pass
            for row_index, row in enumerate(rows):
                for column_index, value in enumerate(row[:column_count]):
                    cell = table.cell(row_index, column_index)
                    cell.text = str(value)
                    # Editor text in a table must always read as body copy,
                    # never as a heading or another inherited style.
                    for paragraph in cell.paragraphs:
                        paragraph.style = document.styles["Normal"]
                if row_index < len(heights) and heights[row_index] is not None:
                    try:
                        row_height = Twips(max(1, min(60000, round(float(heights[row_index]) * 1440 / 96))))
                        table.rows[row_index].height = row_height
                        table.rows[row_index].height_rule = WD_ROW_HEIGHT_RULE.AT_LEAST
                    except (TypeError, ValueError):
                        pass
            continue
        if block.get("kind") == "list":
            list_style = "List Number" if block.get("ordered") else "List Bullet"
            for item in block.get("items", []):
                add_paragraph_with_breaks(document, str(item), style=list_style)
            continue
        text = str(block.get("text", ""))
        if block.get("kind") == "heading":
            level = max(1, min(6, int(block.get("level", 1))))
            add_paragraph_with_breaks(document, text, style=f"Heading {level}")
        else:
            add_paragraph_with_breaks(document, text, style="Normal")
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
