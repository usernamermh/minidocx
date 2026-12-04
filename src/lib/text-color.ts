export type PaletteColor = { value: string; label: string };

/** 初始色板：常用颜色，顺序即默认展示顺序（之后按使用频率重排）。 */
export const COLOR_PALETTE: PaletteColor[] = [
  { value: "#ff5252", label: "红" },
  { value: "#40a9ff", label: "蓝" },
  { value: "#73d13d", label: "绿" },
  { value: "#ffa940", label: "橙" },
  { value: "#b37feb", label: "紫" },
  { value: "#8c8c8c", label: "灰" },
];

const NON_COLORS = new Set(["inherit", "initial", "unset", "revert", "revert-layer", "transparent", "currentcolor", "auto", "none"]);

/**
 * 把浏览器能给出的颜色写法统一成 #rrggbb。
 * 命名色与关键字不参与保存（DOCX 只记录具体色值），返回 null 表示“没有颜色”。
 */
export function normalizeHexColor(value: string | null | undefined): string | null {
  if (!value) return null;
  const text = value.trim().toLowerCase();
  if (!text || NON_COLORS.has(text)) return null;
  const rgb = /^rgba?\(\s*(\d{1,3})\s*[, ]\s*(\d{1,3})\s*[, ]\s*(\d{1,3})/.exec(text);
  if (rgb) {
    const channels = rgb.slice(1, 4).map((channel) => Math.min(255, Number(channel)).toString(16).padStart(2, "0"));
    return `#${channels.join("")}`;
  }
  const hex = /^#?([0-9a-f]{3}|[0-9a-f]{6})$/.exec(text);
  if (!hex) return null;
  const digits = hex[1].length === 3 ? [...hex[1]].map((digit) => digit + digit).join("") : hex[1];
  return `#${digits}`;
}

export type ColorUsage = Record<string, number>;

const MAX_USAGE_COUNT = 1_000_000;

/** 解析本地保存的使用次数；脏数据一律回落为空计数，不阻塞主流程。 */
export function parseColorUsage(raw: string | null): ColorUsage {
  if (!raw) return {};
  try {
    const parsed = JSON.parse(raw) as unknown;
    if (!parsed || typeof parsed !== "object" || Array.isArray(parsed)) return {};
    const usage: ColorUsage = {};
    Object.entries(parsed as Record<string, unknown>).forEach(([key, value]) => {
      if (typeof value !== "number" || !Number.isFinite(value) || value <= 0) return;
      const color = normalizeHexColor(key);
      if (color) usage[color] = Math.min(MAX_USAGE_COUNT, Math.round(value));
    });
    return usage;
  } catch { return {}; }
}

/** 记录一次使用；返回新对象，调用方负责持久化。 */
export function recordColorUsage(usage: ColorUsage, color: string): ColorUsage {
  const normalized = normalizeHexColor(color);
  if (!normalized) return usage;
  return { ...usage, [normalized]: Math.min(MAX_USAGE_COUNT, (usage[normalized] ?? 0) + 1) };
}

/** 按使用次数从高到低排序；次数相同保持初始顺序（Array.sort 稳定）。 */
export function orderedPalette(palette: PaletteColor[], usage: ColorUsage): PaletteColor[] {
  return palette
    .map((entry, index) => ({ entry, index, count: usage[entry.value] ?? 0 }))
    .sort((left, right) => right.count - left.count || left.index - right.index)
    .map(({ entry }) => entry);
}
