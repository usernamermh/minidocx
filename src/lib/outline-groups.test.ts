import { describe, expect, it } from "vitest";
import { outlineGroupAnchors, outlineRulePositions } from "./outline-groups";

const mixedLevels = [
  { index: 0, level: 1 }, // L1 第一章
  { index: 1, level: 2 }, // L2 1.1
  { index: 2, level: 3 }, // L3 1.1.1
  { index: 3, level: 2 }, // L2 1.2
  { index: 4, level: 3 }, // L3 1.2.1
  { index: 5, level: 4 }, // L4 1.2.1.1
  { index: 6, level: 1 }, // L1 第二章
  { index: 7, level: 2 }, // L2 2.1
  { index: 8, level: 3 }, // L3 2.1.1
];

describe("outlineGroupAnchors", () => {
  it("2–3 级目录按被隐藏的 1 级标题分组", () => {
    const anchors = outlineGroupAnchors(mixedLevels, 1);
    expect([1, 2, 3, 4].map((index) => anchors.get(index))).toEqual([0, 0, 0, 0]);
    expect([7, 8].map((index) => anchors.get(index))).toEqual([6, 6]);
  });

  it("3–4 级目录按被隐藏的 2 级标题分组", () => {
    const anchors = outlineGroupAnchors(mixedLevels, 2);
    expect(anchors.get(2)).toBe(1);
    expect(anchors.get(4)).toBe(3);
    expect(anchors.get(5)).toBe(3);
    expect(anchors.get(8)).toBe(7);
  });

  it("层级跳跃时回退到最近的更浅祖先", () => {
    const anchors = outlineGroupAnchors(
      [
        { index: 0, level: 1 },
        { index: 1, level: 3 },
        { index: 2, level: 4 },
        { index: 3, level: 1 },
        { index: 4, level: 3 },
      ],
      2,
    );
    expect(anchors.get(1)).toBe(0);
    expect(anchors.get(2)).toBe(0);
    expect(anchors.get(4)).toBe(3);
  });

  it("文档中没有任何分组层级标题时所有条目归为一组", () => {
    const anchors = outlineGroupAnchors(
      [
        { index: 0, level: 2 },
        { index: 1, level: 3 },
      ],
      1,
    );
    expect([...anchors.values()]).toEqual([null, null]);
  });

  it("空目录返回空映射", () => {
    expect(outlineGroupAnchors([], 1).size).toBe(0);
  });
});

describe("outlineRulePositions", () => {
  it("主导航 2–3 级时，两个 1 级分组各有一道首尾横线", () => {
    const visible = mixedLevels.filter((item) => item.level >= 2 && item.level <= 3);
    const anchors = outlineGroupAnchors(mixedLevels, 1);
    const positions = outlineRulePositions(visible.map((item) => anchors.get(item.index) ?? null));
    // 6 个可见条目：组首、第一章组的结束/第二章组的开始、组尾。
    expect(positions).toEqual([0, 4, 6]);
  });

  it("主导航 3–4 级时，三个 2 级分组之间共用边界线", () => {
    const visible = mixedLevels.filter((item) => item.level >= 3 && item.level <= 4);
    const anchors = outlineGroupAnchors(mixedLevels, 2);
    const positions = outlineRulePositions(visible.map((item) => anchors.get(item.index) ?? null));
    expect(visible.map((item) => item.index)).toEqual([2, 4, 5, 8]);
    expect(positions).toEqual([0, 1, 3, 4]);
  });

  it("只有一个分组时只在列表首尾各画一道线", () => {
    expect(outlineRulePositions([0, 0, 0])).toEqual([0, 3]);
    expect(outlineRulePositions([null, null])).toEqual([0, 2]);
  });

  it("空导航不画线", () => {
    expect(outlineRulePositions([])).toEqual([]);
  });
});
