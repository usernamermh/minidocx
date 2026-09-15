const SEPARATOR_CELL = /^:?-+:?$/;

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
      .map((cell) => cell.trim());
    if (cells.length < 2) continue;
    if (cells.every((cell) => SEPARATOR_CELL.test(cell))) continue;
    rows.push(cells);
  }
  if (rows.length === 0) return null;
  const columnCount = Math.max(...rows.map((row) => row.length));
  return rows.map((row) => Array.from({ length: columnCount }, (_, index) => row[index] ?? ""));
}
