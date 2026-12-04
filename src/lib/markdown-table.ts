const SEPARATOR_CELL = /^:?-+:?$/;

/** 去掉单元格里的 Markdown 行内样式标记，只保留文字本身。 */
function stripInlineMarkdown(text: string): string {
  return text
    .replace(/\*\*(?=\S)([\s\S]*?\S)\*\*/g, "$1")
    .replace(/__(?=\S)([\s\S]*?\S)__/g, "$1")
    .replace(/~~(?=\S)([\s\S]*?\S)~~/g, "$1")
    .replace(/`([^`\n]+?)`/g, "$1")
    .replace(/\*(?=\S)([^*\n]*?\S)\*/g, "$1")
    .replace(/_(?=\S)([^_\n]*?\S)_/g, "$1");
}

/**
 * Parse the first Markdown table block in `text`.
 *
 * Supported syntax follows the common GFM pipe table: an optional leading and
 * trailing pipe per line, cells separated by `|`, and a separator row made of
 * dashes (with optional alignment colons). The separator row is metadata, so
 * it is dropped; the first data row (usually the header) becomes row 0 of the
 * returned table. Ragged rows are padded with empty cells. Blank lines are
 * tolerated between rows, which happens when a table is copied from a viewer
 * that renders each row as its own block.
 */
/**
 * 判断剪贴板文本里是否含有 GFM 管道表格（必须有表头分隔行）。
 * 仅凭“出现 |”判断会把代码或普通文字误认成表格。
 */
export function looksLikeMarkdownTable(text: string): boolean {
  const lines = text.split(/\r?\n/).map((line) => line.trim()).filter(Boolean);
  let hasSeparator = false;
  let hasDataRow = false;
  for (const line of lines) {
    if (!line.includes("|")) continue;
    const cells = line.replace(/^\|/, "").replace(/\|$/, "").split("|").map((cell) => cell.trim());
    if (cells.length < 2) continue;
    if (cells.every((cell) => SEPARATOR_CELL.test(cell))) hasSeparator = true;
    else hasDataRow = true;
  }
  return hasSeparator && hasDataRow;
}

export function parseMarkdownTable(text: string): string[][] | null {
  const rows: string[][] = [];
  for (const rawLine of text.split(/\r?\n/)) {
    const line = rawLine.trim();
    if (!line) continue;
    if (!line.includes("|")) {
      if (rows.length > 0) break;
      continue;
    }
    const cells = line
      .replace(/^\|/, "")
      .replace(/\|$/, "")
      .split("|")
      .map((cell) => stripInlineMarkdown(cell.trim()));
    if (cells.length < 2) continue;
    if (cells.every((cell) => SEPARATOR_CELL.test(cell))) continue;
    rows.push(cells);
  }
  if (rows.length === 0) return null;
  const columnCount = Math.max(...rows.map((row) => row.length));
  return rows.map((row) => Array.from({ length: columnCount }, (_, index) => row[index] ?? ""));
}
