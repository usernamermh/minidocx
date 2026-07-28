import { describe, expect, it } from "vitest";
import { normalizeDocument } from "./document-model";
import { createOutlineIndex } from "./outline-index";

describe("createOutlineIndex", () => {
  it("indexes headings without adding body paragraphs to navigation", () => {
    const document = normalizeDocument({
      blocks: [
        { kind: "heading", text: "第一章", level: 0 },
        { kind: "paragraph", text: "正文" },
        { kind: "heading", text: "第一节", level: 1 },
        { kind: "heading", text: "第二章", level: 0 },
      ],
    });

    expect(createOutlineIndex(document.blocks).entries).toEqual([
      { id: "heading-0", blockIndex: 0, text: "第一章", level: 0, parentId: null },
      { id: "heading-2", blockIndex: 2, text: "第一节", level: 1, parentId: "heading-0" },
      { id: "heading-3", blockIndex: 3, text: "第二章", level: 0, parentId: null },
    ]);
  });
});
