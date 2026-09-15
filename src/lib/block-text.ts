export const TEXT_NODE = 3;

type ChildNodeLike = {
  nodeType: number;
  nodeValue: string | null;
  childNodes: Iterable<ChildNodeLike> & { readonly length: number };
  tagName?: string;
};

const BLOCK_TAGS = new Set([
  "P", "DIV", "LI", "UL", "OL", "H1", "H2", "H3", "H4", "H5", "H6",
  "BLOCKQUOTE", "PRE", "TR",
]);

/**
 * Walk a DOM-like node and collect its visible text, preserving layout that
 * ``textContent`` throws away: ``<br>`` becomes a newline and block-level
 * children are separated by newlines (a table cell holding two paragraphs, or
 * a paragraph split into nested divs, must not glue its lines together).
 */
export function textWithBreaks(node: ChildNodeLike): string {
  let result = "";
  const visit = (current: ChildNodeLike, isRoot: boolean): void => {
    if (current.nodeType === TEXT_NODE) {
      result += current.nodeValue ?? "";
      return;
    }
    if (current.tagName === "BR") {
      result += "\n";
      return;
    }
    const isBlock = current.tagName !== undefined && BLOCK_TAGS.has(current.tagName);
    if (isBlock && !isRoot && result.length > 0 && !result.endsWith("\n")) result += "\n";
    for (const child of current.childNodes) visit(child, false);
    if (isBlock && !isRoot && result.length > 0 && !result.endsWith("\n")) result += "\n";
  };
  visit(node, true);
  return result;
}

/**
 * Editor text for a block, preserving every content newline. A paragraph that
 * only contains line-break markers counts as empty, and a non-block container
 * (a table cell) drops the structural newline left after its last child.
 */
export function blockText(element: ChildNodeLike): string {
  const result = textWithBreaks(element);
  if (/^\n+$/.test(result)) return "";
  const rootIsBlock = element.tagName !== undefined && BLOCK_TAGS.has(element.tagName);
  return rootIsBlock ? result : result.replace(/\n$/, "");
}
