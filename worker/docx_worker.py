"""Small, line-oriented DOCX worker primitives for the desktop host.

The worker owns OOXML transformations so the WebView never needs to retain
Word style tables or binary DOCX payloads in its JavaScript heap.
"""

from __future__ import annotations

import json
import os
import re
import sys
import tempfile
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Pt
from docx.shared import RGBColor
from docx.shared import Twips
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


def paragraph_runs(paragraph: ET.Element) -> list | None:
    """Split a paragraph into colored text runs.

    Returns ``None`` when nothing in the paragraph carries an explicit color, so
    plain documents keep the compact ``text``-only payload.  Adjacent runs with
    the same color are merged to keep the JSON small.
    """
    runs: list[dict] = []
    color = None

    def add(text: str, run_color: str | None) -> None:
        if not text:
            return
        if runs and runs[-1].get("color") == run_color:
            runs[-1]["text"] += text
            return
        runs.append({"text": text} if run_color is None else {"text": text, "color": run_color})

    for node in paragraph.iter():
        if node.tag == qn("r"):
            color = run_color(node)
        elif node.tag == qn("t"):
            add(node.text or "", color)
        elif node.tag in (qn("br"), qn("cr")):
            add("\n", color)
        elif node.tag == qn("tab"):
            add("\t", color)
        elif node.tag == qn("noBreakHyphen"):
            add("\u2011", color)
        elif node.tag == qn("softHyphen"):
            add("\u00ad", color)
    if not any(run.get("color") for run in runs):
        return None
    return runs


def run_color(run: ET.Element) -> str | None:
    """Read the explicit ``w:rPr/w:color`` value of one run as ``#rrggbb``."""
    properties = run.find(qn("rPr"))
    color = properties.find(qn("color")) if properties is not None else None
    if color is None:
        return None
    value = color.get(qn("val"))
    if value is None or len(value) != 6:
        return None
    try:
        int(value, 16)
    except ValueError:
        return None
    return "#" + value.lower()


def paragraph_block(paragraph: ET.Element, style_levels: dict[str, int]) -> dict:
    """Map one OOXML paragraph into the supported editor vocabulary."""
    text = paragraph_text(paragraph)
    style = paragraph.find("./" + qn("pPr") + "/" + qn("pStyle"))
    style_id = style.get(qn("val"), "") if style is not None else ""
    lowered_style_id = style_id.lower().replace(" ", "")
    if "codeblock" in lowered_style_id or style_id.lower().startswith("code"):
        return {"kind": "code", "text": text}
    # Code blocks written by this editor use a shaded monospace paragraph
    # (no named style), so recognize them by that visual marker.
    ppr = paragraph.find(qn("pPr"))
    if ppr is not None and ppr.find(qn("shd")) is not None:
        run = paragraph.find(qn("r"))
        rpr = run.find(qn("rPr")) if run is not None else None
        if rpr is not None and rpr.find(qn("rFonts")) is not None:
            return {"kind": "code", "text": text}
    lowered_style_id = style_id.lower().replace(" ", "")
    if "listbullet" in lowered_style_id:
        return with_runs({"kind": "list-item", "ordered": False, "text": text}, paragraph)
    if "listnumber" in lowered_style_id:
        return with_runs({"kind": "list-item", "ordered": True, "text": text}, paragraph)
    level = style_levels.get(style_id)
    if level is None and style_id.lower().startswith("heading"):
        suffix = style_id[7:].strip()
        level = int(suffix) if suffix.isdigit() else None
    elif level is None and style_id.startswith("L") and style_id[1:].isdigit():
        level = int(style_id[1:]) + 1
    return with_runs(
        {
            "kind": "heading" if level and 1 <= level <= 6 else "paragraph",
            "level": level if level and 1 <= level <= 6 else 0,
            "text": text,
        },
        paragraph,
    )


def with_runs(block: dict, paragraph: ET.Element) -> dict:
    runs = paragraph_runs(paragraph)
    if runs is not None:
        block["runs"] = runs
    return block


def table_block(table: ET.Element) -> dict:
    rows = []
    row_runs = []
    colored = False
    for row in table.findall(qn("tr")):
        cells = []
        cell_runs = []
        for cell in row.findall(qn("tc")):
            paragraphs = cell.findall(qn("p"))
            text = "\n".join(paragraph_text(paragraph) for paragraph in paragraphs)
            cells.append(text)
            # Only single-paragraph cells can carry runs: a multi-paragraph cell
            # would need a newline between runs, which the editor model does not use.
            runs = paragraph_runs(paragraphs[0]) if len(paragraphs) == 1 else None
            if runs is not None and "".join(run["text"] for run in runs) == text:
                cell_runs.append(runs)
                colored = True
            else:
                cell_runs.append(None)
        rows.append(cells)
        row_runs.append(cell_runs)
    block = {"kind": "table", "rows": rows}
    if colored:
        block["rowRuns"] = row_runs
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



def add_code_block(document, text):
    """Write a code block as one shaded paragraph; embedded newlines become line breaks.

    Uses the built-in "Normal" paragraph plus explicit shading and monospace font so
    no external Word style (e.g. CodeBlock) is required.
    """
    paragraph = document.add_paragraph()
    paragraph.paragraph_format.left_indent = Twips(240)
    paragraph.paragraph_format.right_indent = Twips(240)
    shading = OxmlElement("w:shd")
    shading.attrib["{http://schemas.openxmlformats.org/wordprocessingml/2006/main}val"] = "clear"
    shading.attrib["{http://schemas.openxmlformats.org/wordprocessingml/2006/main}color"] = "auto"
    shading.attrib["{http://schemas.openxmlformats.org/wordprocessingml/2006/main}fill"] = "F2F2F2"
    paragraph._p.get_or_add_pPr().append(shading)
    run = paragraph.add_run()
    run.font.name = "Consolas"
    run.font.size = Pt(9)
    lines = str(text).replace("\r\n", "\n").replace("\r", "\n").split("\n")
    for index, line in enumerate(lines):
        if index > 0:
            run.add_break()
        run.add_text(line)
    return paragraph


def normalize_runs(text: str, runs) -> list[dict]:
    """Validate the run list sent by the editor; fall back to one plain run.

    Colour runs are a rendering aid, never content: anything that does not add
    up exactly to ``text`` is discarded instead of risking a changed document.
    """
    normalized_text = str(text).replace("\r\n", "\n").replace("\r", "\n")
    if not isinstance(runs, list) or not runs:
        return [{"text": normalized_text}]
    result: list[dict] = []
    for run in runs:
        if not isinstance(run, dict):
            return [{"text": normalized_text}]
        value = str(run.get("text", ""))
        color = None
        if run.get("color") is not None:
            match = re.fullmatch(r"#([0-9a-fA-F]{6})", str(run.get("color")))
            if match is None:
                return [{"text": normalized_text}]
            color = match.group(1).upper()
        if not value:
            continue
        if result and result[-1].get("color") == color:
            result[-1]["text"] += value
        else:
            result.append({"text": value, "color": color} if color else {"text": value})
    if "".join(run["text"] for run in result) != normalized_text:
        return [{"text": normalized_text}]
    return result


def write_run(paragraph, text: str, color: str | None = None):
    """One Word run; embedded newlines become real line breaks."""
    run = paragraph.add_run()
    if color:
        run.font.color.rgb = RGBColor.from_string(color)
    lines = text.split("\n")
    for index, line in enumerate(lines):
        if index > 0:
            run.add_break()
        run.add_text(line)
    return run


def add_paragraph_with_breaks(container, text, style=None, runs=None):
    """Add a paragraph and write embedded newlines as real Word line breaks."""
    paragraph = container.add_paragraph(style=style)
    for spec in normalize_runs(text, runs):
        write_run(paragraph, spec["text"], spec.get("color"))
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
                blocks[-1]["itemRuns"].append(block.get("runs"))
            else:
                blocks.append({"kind": "list", "ordered": block["ordered"], "items": [block["text"]], "itemRuns": [block.get("runs")]})
        else:
            blocks.append(block)
    # 列表里没有任何彩色文字时不必传 itemRuns，保持和旧版一致的载荷。
    for block in blocks:
        if block.get("kind") == "list" and not any(block.get("itemRuns", [])):
            block.pop("itemRuns", None)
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
    from docx.oxml.ns import qn
    from docx.oxml import OxmlElement
    from docx.shared import Mm
    from docx.shared import Pt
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
            row_runs = block.get("rowRuns") if isinstance(block.get("rowRuns"), list) else []
            for column_index, width in enumerate(widths[:column_count]):
                try:
                    table.columns[column_index].width = Twips(max(1, min(20000, round(float(width) * 1440 / 96))))
                except (TypeError, ValueError):
                    pass
            for row_index, row in enumerate(rows):
                cells_runs = row_runs[row_index] if row_index < len(row_runs) and isinstance(row_runs[row_index], list) else []
                for column_index, value in enumerate(row[:column_count]):
                    cell = table.cell(row_index, column_index)
                    runs = cells_runs[column_index] if column_index < len(cells_runs) else None
                    if runs:
                        paragraph = cell.paragraphs[0]
                        for extra in cell.paragraphs[1:]:
                            extra._element.getparent().remove(extra._element)
                        for spec in normalize_runs(str(value), runs):
                            write_run(paragraph, spec["text"], spec.get("color"))
                    else:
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
        if block.get("kind") == "code":
            add_code_block(document, str(block.get("text", "")))
            continue
        if block.get("kind") == "list":
            list_style = "List Number" if block.get("ordered") else "List Bullet"
            item_runs = block.get("itemRuns") if isinstance(block.get("itemRuns"), list) else []
            for index, item in enumerate(block.get("items", [])):
                runs = item_runs[index] if index < len(item_runs) else None
                add_paragraph_with_breaks(document, str(item), style=list_style, runs=runs)
            continue
        text = str(block.get("text", ""))
        if block.get("kind") == "heading":
            level = max(1, min(6, int(block.get("level", 1))))
            add_paragraph_with_breaks(document, text, style=f"Heading {level}", runs=block.get("runs"))
        else:
            add_paragraph_with_breaks(document, text, style="Normal", runs=block.get("runs"))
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
