import { describe, expect, it } from "vitest";
import { matchHeadingIndex, normalizeViewKey, parseViewState } from "./view-state";

const heading = { index: 4, level: 2, text: "第二章" };

describe("normalizeViewKey", () => {
  it("keeps one key per document regardless of path casing or stray spaces", () => {
    expect(normalizeViewKey("E:\\Docs\\报告.docx")).toBe(normalizeViewKey(" e:\\docs\\报告.docx "));
    expect(normalizeViewKey("E:\\Docs\\报告.docx")).not.toBe(normalizeViewKey("E:\\Docs\\其他.docx"));
  });
});

describe("parseViewState", () => {
  it("returns null for missing or malformed data", () => {
    expect(parseViewState(null)).toBeNull();
    expect(parseViewState("")).toBeNull();
    expect(parseViewState("not json")).toBeNull();
    expect(parseViewState("[1,2]")).toBeNull();
  });

  it("keeps the valid parts of a stored state", () => {
    const state = parseViewState(JSON.stringify({ heading, scrollTop: 640, allBodyCollapsed: true, collapsedSections: [heading] }));
    expect(state).toEqual({ heading, scrollTop: 640, allBodyCollapsed: true, collapsedSections: [heading] });
  });

  it("drops broken fields instead of failing the whole restore", () => {
    const state = parseViewState(JSON.stringify({ heading: { index: "4" }, scrollTop: "640", allBodyCollapsed: "yes", collapsedSections: [heading, { index: 1 }] }));
    expect(state).toEqual({ collapsedSections: [heading] });
  });

  it("clamps negative scroll offsets", () => {
    expect(parseViewState(JSON.stringify({ scrollTop: -30 }))).toEqual({ scrollTop: 0 });
  });
});

describe("matchHeadingIndex", () => {
  const candidates = [
    { index: 0, level: 1, text: "第一章" },
    { index: 5, level: 2, text: "第二章" },
    { index: 9, level: 2, text: "第三章" },
  ];

  it("finds the heading by its saved position", () => {
    expect(matchHeadingIndex(candidates, { index: 5, level: 2, text: "第二章" })).toBe(5);
  });

  it("falls back to level and text when content was inserted above", () => {
    expect(matchHeadingIndex(candidates, { index: 2, level: 2, text: "第二章" })).toBe(5);
  });

  it("returns null when the heading no longer exists or nothing was saved", () => {
    expect(matchHeadingIndex(candidates, { index: 1, level: 2, text: "已删除的章节" })).toBeNull();
    expect(matchHeadingIndex(candidates, undefined)).toBeNull();
  });
});
