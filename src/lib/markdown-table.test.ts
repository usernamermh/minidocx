import { describe, expect, it } from "vitest";
import { parseMarkdownTable } from "./markdown-table";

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
