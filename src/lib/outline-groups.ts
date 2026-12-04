// 主导航只显示较深的标题层级时，较浅的父级标题不会出现在列表里。
// 为了让这些被隐藏的父级边界仍然可见，需要为每个标题找到它归属的
// 「分组锚点」：文档顺序中最近的、层级不深于 groupLevel 的祖先标题。
//
// 例如主导航选择 2–3 级时 groupLevel = 1，同一 L1 下的所有 L2/L3 会拿到
// 相同的锚点；选择 3–4 级时 groupLevel = 2，同一 L2 下的 L3/L4 归为一组。
export type OutlineLevelEntry = { index: number; level: number };

export function outlineGroupAnchors(
  items: readonly OutlineLevelEntry[],
  groupLevel: number,
): Map<number, number | null> {
  const anchors = new Map<number, number | null>();
  let anchor: number | null = null;

  items.forEach((item) => {
    // 遇到分组层级本身或更浅的标题时，后续标题都归属新的分组。
    // 使用 <= 而非 === 是为了容忍层级跳跃（例如 L1 下直接是 L3）。
    if (item.level <= groupLevel) anchor = item.index;
    anchors.set(item.index, anchor);
  });

  return anchors;
}

// 返回横线应插入的位置（以可见条目数组的下标表示）：
// 0 是第一组的开始，items.length 是最后一组的结束，中间值表示在该条目之前插线。
// 相邻两组共用同一条边界线，因为上一组的结束位置就是下一组的开始位置。
export function outlineRulePositions(anchors: readonly (number | null)[]): number[] {
  if (!anchors.length) return [];
  const positions = [0];
  for (let index = 1; index < anchors.length; index += 1) {
    if (anchors[index] !== anchors[index - 1]) positions.push(index);
  }
  positions.push(anchors.length);
  return positions;
}
