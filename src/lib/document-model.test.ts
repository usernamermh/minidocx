import { describe, expect, it } from "vitest";
import { MAX_PARAGRAPH_STYLE_COUNT, normalizeDocument } from "./document-model";

describe("normalizeDocument", () => {
  it("uses the single body style regardless of caller-provided formatting", () => {
    const document = normalizeDocument({
      blocks: [
        { kind: "paragraph", text: "第一段", styleId: "ArbitraryOne" },
        { kind: "paragraph", text: "第二段", styleId: "ArbitraryTwo" },
        { kind: "heading", text: "章节", level: 2 },
      ],
    });

    expect(document.blocks.map((block) => block.text)).toEqual(["第一段", "第二段", "章节"]);
    expect(document.blocks[0]).toMatchObject({ kind: "paragraph", styleId: "Normal" });
    expect(document.blocks[1]).toMatchObject({ kind: "paragraph", styleId: "Normal" });
  });

  it("keeps the exported paragraph-style vocabulary fixed for a thousand body blocks", () => {
    const document = normalizeDocument({
      blocks: Array.from({ length: 1000 }, (_, index) => ({
        kind: "paragraph" as const,
        text: `正文 ${index + 1}`,
        styleId: `format-${index + 1}`,
      })),
    });

    expect(new Set(document.blocks.map((block) => block.styleId))).toEqual(new Set(["Normal"]));
    expect(MAX_PARAGRAPH_STYLE_COUNT).toBe(7);
  });
});
