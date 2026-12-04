import { describe, expect, it } from "vitest";
import { looksLikeMarkdownTable, parseMarkdownTable } from "./markdown-table";

describe("parseMarkdownTable", () => {
  it("parses a GFM table and drops the separator row", () => {
    expect(parseMarkdownTable("| 列1 | 列2 |\n| --- | --- |\n| A | B |\n| C | D |")).toEqual([
      ["列1", "列2"],
      ["A", "B"],
      ["C", "D"],
    ]);
  });

  it("accepts tables without leading or trailing pipes", () => {
    expect(parseMarkdownTable("列1 | 列2\n--- | ---\nA | B")).toEqual([
      ["列1", "列2"],
      ["A", "B"],
    ]);
  });

  it("accepts alignment colons in the separator row", () => {
    expect(parseMarkdownTable("| A | B |\n| :-- | --: |\n| 1 | 2 |")).toEqual([
      ["A", "B"],
      ["1", "2"],
    ]);
  });

  it("strips inline Markdown style markers from cells", () => {
    expect(
      parseMarkdownTable(
        "| **粗体** | *斜体* | _斜体_ | ~~删除~~ | `代码` |\n| --- | --- | --- | --- | --- |\n| snake_case | 2 * 3 | __粗体__ | 普通 | 文本 |",
      ),
    ).toEqual([
      ["粗体", "斜体", "斜体", "删除", "代码"],
      ["snake_case", "2 * 3", "粗体", "普通", "文本"],
    ]);
  });

  it("keeps empty cells and pads ragged rows", () => {
    expect(parseMarkdownTable("| A | B | C |\n| 1 | 2 |")).toEqual([
      ["A", "B", "C"],
      ["1", "2", ""],
    ]);
  });

  it("returns null when there is no pipe table", () => {
    expect(parseMarkdownTable("普通文本，没有表格")).toBeNull();
    expect(parseMarkdownTable("| 单列 |")).toBeNull();
  });

  it("extracts the first table block from surrounding text", () => {
    expect(
      parseMarkdownTable("说明：\n| H1 | H2 |\n| - | - |\n| X | Y |\n后面还有文字"),
    ).toEqual([
      ["H1", "H2"],
      ["X", "Y"],
    ]);
  });

  it("detects a pasted GFM table with aligned separator cells", () => {
    const pasted = [
      "| 分层维度 | 报告内容 | 为什么重要 |",
      "| :--- | :--- | :--- |",
      "| **单次调用 vs. 多次调用** | 分开报告准确率 | 多调用是主要失分点 |",
    ].join("\n");
    expect(looksLikeMarkdownTable(pasted)).toBe(true);
    expect(parseMarkdownTable(pasted)).toHaveLength(2);
  });

  it("does not mistake plain pipes or code for a table", () => {
    expect(looksLikeMarkdownTable("普通文字，没有表格")).toBe(false);
    expect(looksLikeMarkdownTable("a | b\nc | d")).toBe(false);
    expect(looksLikeMarkdownTable("| --- | --- |")).toBe(false);
  });

  it("parses indented tables with blank lines between every row", () => {
    expect(
      parseMarkdownTable(
        "    | 场景        | 说明                          |\n" +
          "\n" +
          "    |-------------|-------------------------------|\n" +
          "\n" +
          "    | 无效 reward | reward 验证失败（如数值异常） |\n" +
          "\n" +
          "    | 采样失败    | 模型生成中断/超时             |\n" +
          "\n" +
          "    | 格式错误    | 输出无法解析                  |\n" +
          "\n" +
          "    | 验证失败    | LLM as verifier 判断无效      |\n" +
          "\n" +
          "    | 超时        | 响应时间过长                  |\n" +
          "\n" +
          "    | 截断        | 被截断的响应                  |",
      ),
    ).toEqual([
      ["场景", "说明"],
      ["无效 reward", "reward 验证失败（如数值异常）"],
      ["采样失败", "模型生成中断/超时"],
      ["格式错误", "输出无法解析"],
      ["验证失败", "LLM as verifier 判断无效"],
      ["超时", "响应时间过长"],
      ["截断", "被截断的响应"],
    ]);
  });
});
