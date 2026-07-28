export const PARAGRAPH_STYLE_IDS = ["Normal", "L0", "L1", "L2", "L3", "L4", "L5"] as const;
export const MAX_PARAGRAPH_STYLE_COUNT = PARAGRAPH_STYLE_IDS.length;

type ParagraphInput = {
  kind: "paragraph";
  text: string;
  styleId?: string;
};

type HeadingInput = {
  kind: "heading";
  text: string;
  level: number;
};

export type DocumentInput = {
  blocks: Array<ParagraphInput | HeadingInput>;
};

export type DocumentBlock = {
  kind: "paragraph" | "heading";
  text: string;
  styleId: (typeof PARAGRAPH_STYLE_IDS)[number];
};

export type DocumentModel = {
  blocks: DocumentBlock[];
};

function headingStyle(level: number): (typeof PARAGRAPH_STYLE_IDS)[number] {
  const boundedLevel = Math.max(0, Math.min(5, Math.trunc(level)));
  return `L${boundedLevel}` as (typeof PARAGRAPH_STYLE_IDS)[number];
}

export function normalizeDocument(input: DocumentInput): DocumentModel {
  return {
    blocks: input.blocks.map((block) => {
      if (block.kind === "heading") {
        return { kind: "heading", text: block.text, styleId: headingStyle(block.level) };
      }
      return { kind: "paragraph", text: block.text, styleId: "Normal" };
    }),
  };
}
