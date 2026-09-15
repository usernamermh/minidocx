import { describe, expect, it } from "vitest";
import { blockText, textWithBreaks, TEXT_NODE } from "./block-text";

type Node = { nodeType: number; nodeValue: string | null; childNodes: Node[]; tagName?: string };

function text(value: string): Node {
  return { nodeType: TEXT_NODE, nodeValue: value, childNodes: [] };
}

function element(tagName: string, childNodes: Node[] = []): Node {
  return { nodeType: 1, nodeValue: null, childNodes, tagName };
}

describe("blockText", () => {
  it("preserves <br> as a newline", () => {
    expect(blockText(element("P", [text("line one"), element("BR"), text("line two")]))).toBe("line one\nline two");
  });

  it("separates block children in a table cell with newlines", () => {
    expect(
      blockText(element("TD", [element("P", [text("first")]), element("P", [text("second")])])),
    ).toBe("first\nsecond");
  });

  it("keeps plain text identical", () => {
    expect(blockText(element("P", [text("if [[ -n \"$X\" ]]; then")]))).toBe("if [[ -n \"$X\" ]]; then");
  });

  it("does not glue text around a nested block", () => {
    expect(blockText(element("P", [text("a"), element("DIV", [text("b")]), text("c")]))).toBe("a\nb\nc");
  });

  it("returns an empty string for empty content", () => {
    expect(blockText(element("P", []))).toBe("");
  });

  it("treats a break-only paragraph as empty", () => {
    expect(blockText(element("P", [element("BR")]))).toBe("");
  });

  it("keeps a trailing content newline inside a paragraph", () => {
    expect(blockText(element("P", [text("line"), element("BR")]))).toBe("line\n");
  });
});

describe("textWithBreaks", () => {
  it("keeps consecutive line breaks", () => {
    expect(textWithBreaks(element("P", [text("a"), element("BR"), element("BR"), text("b")]))).toBe("a\n\nb");
  });

  it("drops only the structural newline after the last block child of a cell", () => {
    expect(blockText(element("TD", [element("P", [text("a")]), element("P", [text("b")])]))).toBe("a\nb");
  });
});
