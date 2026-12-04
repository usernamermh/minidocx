import { describe, expect, it } from "vitest";
import { editorCaretTarget, resolveTextPosition } from "./caret-position";

describe("resolveTextPosition", () => {
  it("maps an offset onto the matching text node", () => {
    expect(resolveTextPosition([3, 4], 0)).toEqual({ index: 0, offset: 0 });
    expect(resolveTextPosition([3, 4], 3)).toEqual({ index: 0, offset: 3 });
    expect(resolveTextPosition([3, 4], 5)).toEqual({ index: 1, offset: 2 });
  });

  it("clamps past the block end onto the last text node", () => {
    expect(resolveTextPosition([3, 4], 99)).toEqual({ index: 1, offset: 4 });
  });

  it("falls back to the first position for blocks without text", () => {
    expect(resolveTextPosition([], 2)).toEqual({ index: 0, offset: 0 });
  });
});

describe("editorCaretTarget", () => {
  it("returns null when the editor has no blocks", () => {
    expect(editorCaretTarget(0, 0)).toBeNull();
  });

  it("maps a caret placed on the editor itself onto the neighbouring block", () => {
    expect(editorCaretTarget(2, 0)).toEqual({ index: 0, atEnd: false });
    expect(editorCaretTarget(2, 1)).toEqual({ index: 1, atEnd: false });
    expect(editorCaretTarget(2, 2)).toEqual({ index: 1, atEnd: true });
    expect(editorCaretTarget(2, 9)).toEqual({ index: 1, atEnd: true });
  });
});
