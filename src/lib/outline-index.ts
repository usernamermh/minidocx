import type { DocumentBlock } from "./document-model";

export type OutlineEntry = {
  id: string;
  blockIndex: number;
  text: string;
  level: number;
  parentId: string | null;
};

export type OutlineIndex = {
  entries: OutlineEntry[];
};

function outlineLevel(styleId: DocumentBlock["styleId"]): number | null {
  if (styleId === "Normal") return null;
  return Number(styleId.slice(1));
}

export function createOutlineIndex(blocks: DocumentBlock[]): OutlineIndex {
  const ancestors: OutlineEntry[] = [];
  const entries: OutlineEntry[] = [];

  blocks.forEach((block, blockIndex) => {
    if (block.kind !== "heading") return;
    const level = outlineLevel(block.styleId);
    if (level === null) return;
    while (ancestors.length > 0 && ancestors.at(-1)!.level >= level) ancestors.pop();
    const entry: OutlineEntry = {
      id: `heading-${blockIndex}`,
      blockIndex,
      text: block.text,
      level,
      parentId: ancestors.at(-1)?.id ?? null,
    };
    entries.push(entry);
    ancestors.push(entry);
  });

  return { entries };
}
