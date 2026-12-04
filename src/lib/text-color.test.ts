// @vitest-environment node
import { describe, expect, it } from "vitest";
import { COLOR_PALETTE, normalizeHexColor, orderedPalette, parseColorUsage, recordColorUsage } from "./text-color";

describe("文本颜色工具", () => {
  it("把常见颜色写法统一成小写 #rrggbb", () => {
    expect(normalizeHexColor("#FF5252")).toBe("#ff5252");
    expect(normalizeHexColor("ff5252")).toBe("#ff5252");
    expect(normalizeHexColor("#f52")).toBe("#ff5522");
    expect(normalizeHexColor("rgb(64, 169, 255)")).toBe("#40a9ff");
    expect(normalizeHexColor("rgb(64,169,255)")).toBe("#40a9ff");
    expect(normalizeHexColor("rgba(64, 169, 255, 0.5)")).toBe("#40a9ff");
    expect(normalizeHexColor("rgb(255,255,255)")).toBe("#ffffff");
  });

  it("无法映射到具体色值的输入返回 null", () => {
    expect(normalizeHexColor(null)).toBeNull();
    expect(normalizeHexColor(undefined)).toBeNull();
    expect(normalizeHexColor("")).toBeNull();
    expect(normalizeHexColor("  ")).toBeNull();
    expect(normalizeHexColor("inherit")).toBeNull();
    expect(normalizeHexColor("currentColor")).toBeNull();
    expect(normalizeHexColor("transparent")).toBeNull();
    expect(normalizeHexColor("#12345")).toBeNull();
    expect(normalizeHexColor("red")).toBeNull();
    expect(normalizeHexColor("rgb(300, 20, 999)")).toBe("#ff14ff");
    expect(normalizeHexColor("rgba(1,2)")).toBeNull();
  });

  it("色板按使用次数排序，次数相同保持初始顺序", () => {
    expect(orderedPalette(COLOR_PALETTE, {}).map((entry) => entry.label)).toEqual(["红", "蓝", "绿", "橙", "紫", "灰"]);
    const usage = { "#8c8c8c": 5, "#40a9ff": 3, "#ff5252": 3 };
    expect(orderedPalette(COLOR_PALETTE, usage).map((entry) => entry.label)).toEqual(["灰", "红", "蓝", "绿", "橙", "紫"]);
  });

  it("使用次数解析丢弃脏数据并归一化键", () => {
    expect(parseColorUsage(null)).toEqual({});
    expect(parseColorUsage("not json")).toEqual({});
    expect(parseColorUsage("[1,2]")).toEqual({});
    expect(parseColorUsage(JSON.stringify({ "#FF5252": 2, "#40a9ff": -1, "red": 3, "#73d13d": "8", "#b37feb": 0 }))).toEqual({ "#ff5252": 2 });
  });

  it("记录使用返回新对象，非法颜色不计数", () => {
    const before = { "#ff5252": 1 };
    const after = recordColorUsage(before, "#FF5252");
    expect(before).toEqual({ "#ff5252": 1 });
    expect(after).toEqual({ "#ff5252": 2 });
    expect(recordColorUsage(before, "red")).toBe(before);
    expect(recordColorUsage(before, "")).toBe(before);
  });
});
