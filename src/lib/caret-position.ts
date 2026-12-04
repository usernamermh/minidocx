// Pure helpers for keeping the caret in place when a block's tag is replaced.
// The editor counts caret offsets across the block's text nodes only, so the
// same unit is used when the caret is put back into the new element.
export type TextPosition = { index: number; offset: number };

export function resolveTextPosition(lengths: number[], offset: number): TextPosition {
  let remaining = Math.max(0, Math.trunc(Number.isFinite(offset) ? offset : 0));
  for (let index = 0; index < lengths.length; index += 1) {
    if (remaining <= lengths[index]) return { index, offset: remaining };
    remaining -= lengths[index];
  }
  const index = lengths.length - 1;
  return index >= 0 ? { index, offset: lengths[index] } : { index: 0, offset: 0 };
}

/**
 * Maps a selection that sits directly on the editor element onto a child block.
 * Chromium represents the caret this way when it is placed before the first
 * character (Home / click at the very start), and `Range.intersectsNode` then
 * reports no paragraph even though the user is clearly inside one.
 */
export function editorCaretTarget(childCount: number, offset: number): { index: number; atEnd: boolean } | null {
  if (childCount <= 0) return null;
  const clamped = Math.max(0, Math.trunc(Number.isFinite(offset) ? offset : 0));
  if (clamped < childCount) return { index: clamped, atEnd: false };
  return { index: childCount - 1, atEnd: true };
}
