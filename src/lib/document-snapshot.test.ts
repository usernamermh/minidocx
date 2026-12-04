// @vitest-environment node
/// <reference types="vite/client" />
import ts from "typescript";
import { describe, expect, it, vi } from "vitest";
import { blockText, TEXT_NODE } from "./block-text";
import { DocumentSaveState } from "./document-save-state";
import { normalizeHexColor } from "./text-color";
import mainSource from "../main.ts?raw";

type TextNode = { nodeType: number; nodeValue: string; textContent: string; childNodes: [] };
type MockNode = MockElement | TextNode;

function text(value: string): TextNode {
  return { nodeType: TEXT_NODE, nodeValue: value, textContent: value, childNodes: [] };
}

class MockElement {
  readonly nodeType = 1;
  readonly nodeValue = null;
  readonly tagName: string;
  readonly style: Record<string, string> = {};
  readonly dataset: Record<string, string> = {};
  readonly attributes: Record<string, string> = {};
  readonly classes = new Set<string>();
  readonly classList = { contains: (name: string) => this.classes.has(name) };
  value = "";
  rect = { width: 900, height: 100 };
  readonly getBoundingClientRect = vi.fn(() => this.rect);

  constructor(tag: string, public childNodes: MockNode[] = []) {
    this.tagName = tag.toUpperCase();
  }

  getAttribute(name: string): string | null { return this.attributes[name] ?? null; }

  get children(): MockElement[] {
    return this.childNodes.filter((node): node is MockElement => node instanceof MockElement);
  }

  get textContent(): string {
    return this.childNodes.map((node) => node.textContent).join("");
  }

  get rows(): MockElement[] { return this.querySelectorAll("tr"); }
  get cells(): MockElement[] { return this.children.filter((node) => /^(TH|TD)$/.test(node.tagName)); }

  querySelectorAll(selector: string): MockElement[] {
    if (selector === ":scope > li") return this.children.filter((node) => node.tagName === "LI");
    const descendants = this.children.flatMap((node): MockElement[] => [node, ...node.descendants()]);
    if (selector === ".code-editor") return descendants.filter((node) => node.classes.has("code-editor"));
    return descendants.filter((node) => selector.toUpperCase().split(",").includes(node.tagName));
  }

  private descendants(): MockElement[] {
    return this.children.flatMap((node): MockElement[] => [node, ...node.descendants()]);
  }
}

function element(tag: string, ...nodes: MockNode[]): MockElement {
  return new MockElement(tag, nodes);
}

// 仅编译真实函数声明，避免导入 main.ts 时执行浏览器初始化和定时器。
const sourceFile = ts.createSourceFile("main.ts", mainSource, ts.ScriptTarget.Latest, true, ts.ScriptKind.TS);
const functionNames = ["documentBlocks", "documentSnapshot", "updateDocumentSaveState", "resetDocumentSaveState", "saveDocx", "colorRuns", "runsForBlock", "inlineColorOf"];
const extractedFunctions = functionNames.map((name) => {
  const declaration = sourceFile.statements.find((node) => ts.isFunctionDeclaration(node) && node.name?.text === name);
  if (!declaration) throw new Error(`main.ts 缺少待测函数 ${name}`);
  return declaration.getText(sourceFile);
}).join("\n");
const compiledFunctions = ts.transpileModule(extractedFunctions, {
  compilerOptions: { target: ts.ScriptTarget.ES2022, module: ts.ModuleKind.None },
}).outputText;

type TextRun = { text: string; color?: string };
type Snapshot = {
  blocks: Array<{
    kind: string;
    level?: number;
    text?: string;
    ordered?: boolean;
    items?: string[];
    itemRuns?: (TextRun[] | null)[];
    runs?: TextRun[];
    rows?: string[][];
    rowRuns?: (TextRun[] | null)[][];
    widths?: number[];
    heights?: (number | null)[];
  }>;
  page: { widthMm: number; heightMm: number };
};
type Harness = {
  documentBlocks: () => Snapshot["blocks"];
  documentSnapshot: () => string;
  updateDocumentSaveState: () => void;
  resetDocumentSaveState: () => void;
  saveDocx: () => Promise<void>;
};

function harness(editor: MockElement | null) {
  const state = new DocumentSaveState();
  const saveDocx = vi.fn(async (_payload: string, _path: string) => JSON.stringify({ saved: "E:/snapshot.docx" }));
  const setStatus = vi.fn();
  const setDocumentWindowTitle = vi.fn();
  const create = new Function("editor", "Node", "HTMLElement", "blockText", "documentSaveState", "nativeBridge", "setStatus", "setDocumentState", "setDocumentWindowTitle", "normalizeHexColor", `
    const page = { widthMm: 210, heightMm: 297 };
    let documentPath = null;
    let saveInProgress = false;
    let fileOperationInProgress = false;
    ${compiledFunctions}
    return { ${functionNames.join(", ")} };
  `) as (...args: unknown[]) => Harness;
  const functions = create(editor, { TEXT_NODE }, MockElement, blockText, state, () => ({ saveDocx }), setStatus, vi.fn(), setDocumentWindowTitle, normalizeHexColor);
  return { ...functions, state, bridgeSave: saveDocx, setStatus };
}

function tableFixture(widths: string[] = ["120.5px", "240px"]) {
  const first = element("tr", element("th", text("列一")), element("th", text("列二")));
  first.cells.forEach((cell, index) => { cell.style.width = widths[index] ?? ""; });
  first.style.height = "35.5px";
  first.dataset.userHeight = "1";
  const second = element("tr", element("td", text("正文")), element("td", text("第二格")));
  second.style.height = "99px";
  const table = element("table", element("tbody", first, second));
  return { table, first, second };
}

function expectNoRectReads(node: MockElement): void {
  expect(node.getBoundingClientRect).not.toHaveBeenCalled();
  node.children.forEach(expectNoRectReads);
}

describe("main.ts 文档快照与未保存状态回归", () => {
  it("空编辑器首次输入的直属 Text 节点进入快照并标记未保存，撤销后恢复干净", () => {
    const editor = element("div");
    const app = harness(editor);
    app.resetDocumentSaveState();
    expect(app.documentBlocks()).toEqual([]);
    expect(app.state.isDirty).toBe(false);

    editor.childNodes.push(text("第一行\n保留空格  "));
    app.updateDocumentSaveState();
    expect(app.documentBlocks()).toEqual([{ kind: "paragraph", level: 0, text: "第一行\n保留空格  " }]);
    expect(app.state.isDirty).toBe(true);

    editor.childNodes = [];
    app.updateDocumentSaveState();
    expect(app.state.isDirty).toBe(false);
  });

  it("直属文本与元素保持原有顺序，忽略空 Text 和注释但保留空白文本", () => {
    const comment = { nodeType: 8, nodeValue: "注释", textContent: "注释", childNodes: [] } as TextNode;
    const editor = element("div", text("前"), element("p", text("中")), text(""), comment, text(" "), text("后"));
    expect(harness(editor).documentBlocks()).toEqual([
      { kind: "paragraph", level: 0, text: "前" },
      { kind: "paragraph", level: 0, text: "中" },
      { kind: "paragraph", level: 0, text: " " },
      { kind: "paragraph", level: 0, text: "后" },
    ]);
  });

  it("普通段落、标题和列表通过真实 blockText 保留换行与区块类型", () => {
    const editor = element("div",
      element("h2", text("标题")),
      element("p", text("第一行"), element("br"), text("第二行")),
      element("p", element("br")),
      element("ol", element("li", text("有序一")), element("li", text("有序二"))),
      element("ul", element("li", text("无序"))),
    );
    expect(harness(editor).documentBlocks()).toEqual([
      { kind: "heading", level: 2, text: "标题" },
      { kind: "paragraph", level: 0, text: "第一行\n第二行" },
      { kind: "paragraph", level: 0, text: "" },
      { kind: "list", ordered: true, items: ["有序一", "有序二"] },
      { kind: "list", ordered: false, items: ["无序"] },
    ]);
  });

  it("缺少编辑器时安全返回空区块", () => {
    expect(harness(null).documentBlocks()).toEqual([]);
  });

  it("表格尺寸来自 style，折叠和缩放不会改变快照或误标未保存", async () => {
    const { table, first, second } = tableFixture();
    const app = harness(element("div", table));
    const baseline = app.documentSnapshot();
    expect(JSON.parse(baseline).blocks).toEqual([{
      kind: "table", rows: [["列一", "列二"], ["正文", "第二格"]], widths: [120.5, 240], heights: [35.5, null],
    }]);
    app.resetDocumentSaveState();

    table.classes.add("body-folded");
    table.style.display = "none";
    [table, first, second, ...first.cells, ...second.cells].forEach((node) => { node.rect = { width: 0, height: 0 }; });
    app.updateDocumentSaveState();
    expect(app.documentSnapshot()).toBe(baseline);
    expect(app.state.isDirty).toBe(false);

    table.classes.delete("body-folded");
    table.style.display = "";
    table.style.transform = "scale(1.8)";
    [table, first, second, ...first.cells, ...second.cells].forEach((node) => { node.rect = { width: 1800, height: 180 }; });
    app.updateDocumentSaveState();
    expect(app.documentSnapshot()).toBe(baseline);
    expect(app.state.isDirty).toBe(false);

    await app.saveDocx();
    expect(app.bridgeSave).toHaveBeenCalledExactlyOnceWith(baseline, "");
    expect(app.state.isDirty).toBe(false);
    expectNoRectReads(table);

    first.cells[0].style.width = "121px";
    app.updateDocumentSaveState();
    expect(app.state.isDirty).toBe(true);
  });

  it.each([["", ""], ["120px", ""], ["120px", "0px"]])(
    "未完整指定正数列宽 %j、%j 时不从布局矩形补造尺寸",
    (left, right) => {
      const { table } = tableFixture([left, right]);
      const snapshot = JSON.parse(harness(element("div", table)).documentSnapshot()) as Snapshot;
      expect(snapshot.blocks[0]).not.toHaveProperty("widths");
      expect(snapshot.blocks[0].heights).toEqual([35.5, null]);
      expectNoRectReads(table);
    },
  );

  it("代码快照读取 textarea 当前 value，不包含陈旧 textContent、标题栏或行号", () => {
    const textarea = element("textarea", text("陈旧初始值"));
    textarea.classes.add("code-editor");
    textarea.value = "const value = 1;\n  value++;\n";
    const code = element("div", element("div", text("code 删除")), element("div", text("1 2 3"), textarea));
    code.classes.add("code-block");
    const app = harness(element("div", code));
    app.resetDocumentSaveState();
    expect(app.documentBlocks()).toEqual([{ kind: "code", text: textarea.value }]);
    textarea.value = "";
    app.updateDocumentSaveState();
    expect(app.documentBlocks()).toEqual([{ kind: "code", text: "" }]);
    expect(app.state.isDirty).toBe(true);
  });

  it("实际 saveDocx 提交原始快照，等待保存时发生的后续编辑仍标记未保存", async () => {
    const editor = element("div", text("提交时正文"));
    const app = harness(editor);
    app.resetDocumentSaveState();
    let finishSave!: (response: string) => void;
    app.bridgeSave.mockImplementationOnce(() => new Promise<string>((resolve) => { finishSave = resolve; }));
    const submitted = app.documentSnapshot();
    const saving = app.saveDocx();
    expect(app.bridgeSave).toHaveBeenCalledExactlyOnceWith(submitted, "");

    editor.childNodes = [text("保存期间的新正文")];
    app.updateDocumentSaveState();
    finishSave(JSON.stringify({ saved: "E:/snapshot.docx" }));
    await saving;
    expect(app.state.isDirty).toBe(true);
    expect(app.setStatus).toHaveBeenLastCalledWith("已保存，仍有新的修改未保存");

    editor.childNodes = [text("提交时正文")];
    app.updateDocumentSaveState();
    expect(app.state.isDirty).toBe(false);
  });

  it("行内颜色按颜色切成 runs，相邻同色片段合并，纯文本区块不产生 runs", () => {
    const fontColor = element("font", text("红"));
    fontColor.attributes.color = "#FF5252";
    const sameRed = element("span", text("色"));
    sameRed.style.color = "rgb(255, 82, 82)";
    const blue = element("span", text("蓝"));
    blue.style.color = "#40A9FF";
    const colored = element("p", text("前"), fontColor, sameRed, text("中"), blue);
    const app = harness(element("div", element("p", text("普通")), colored));
    expect(app.documentBlocks()).toEqual([
      { kind: "paragraph", level: 0, text: "普通" },
      {
        kind: "paragraph",
        level: 0,
        text: "前红色中蓝",
        runs: [
          { text: "前" },
          { text: "红色", color: "#ff5252" },
          { text: "中" },
          { text: "蓝", color: "#40a9ff" },
        ],
      },
    ]);
  });

  it("彩色标题与换行都能还原，文字与片段不一致时回退纯文本", () => {
    const red = element("span", text("标题"));
    red.style.color = "#ff5252";
    const heading = element("h2", red, element("br"), text("续"));
    const inner = element("span", text("甲"));
    inner.style.color = "#ff5252";
    const nested = element("p", inner, element("div", text("乙")));
    const blocks = harness(element("div", heading, nested)).documentBlocks();
    expect(blocks[0]).toEqual({
      kind: "heading",
      level: 2,
      text: "标题\n续",
      runs: [{ text: "标题", color: "#ff5252" }, { text: "\n续" }],
    });
    // 嵌套区块让片段文字无法等长还原，颜色让位给内容一致性。
    expect(blocks[1]).toEqual({ kind: "paragraph", level: 0, text: "甲\n乙\n" });
  });

  it("列表项各自保留行内颜色，整份列表没有颜色时不写 itemRuns", () => {
    const coloredItem = element("span", text("彩色项"));
    coloredItem.style.color = "#ffa940";
    const list = element("ul", element("li", coloredItem), element("li", text("普通项")));
    const plainList = element("ol", element("li", text("只有文字")));
    const blocks = harness(element("div", list, plainList)).documentBlocks();
    expect(blocks[0]).toEqual({
      kind: "list",
      ordered: false,
      items: ["彩色项", "普通项"],
      itemRuns: [[{ text: "彩色项", color: "#ffa940" }], null],
    });
    expect(blocks[1]).toEqual({ kind: "list", ordered: true, items: ["只有文字"], itemRuns: undefined });
  });

  it("颜色片段进入保存快照，颜色变化会标记未保存", () => {
    const red = element("span", text("红"));
    red.style.color = "#ff5252";
    const editor = element("div", element("p", red));
    const app = harness(editor);
    app.resetDocumentSaveState();
    expect(app.state.isDirty).toBe(false);
    expect(JSON.parse(app.documentSnapshot()).blocks[0]).toMatchObject({
      text: "红",
      runs: [{ text: "红", color: "#ff5252" }],
    });
    red.style.color = "#40a9ff";
    app.updateDocumentSaveState();
    expect(app.state.isDirty).toBe(true);
  });

  it("表格单元格保留行内颜色，整表无颜色时不写 rowRuns", () => {
    const green = element("span", text("彩色"));
    green.style.color = "#73d13d";
    const coloredTable = element("table", element("tbody",
      element("tr", element("th", text("列一")), element("td", green)),
      element("tr", element("td", text("普通")), element("td", text("第二格"))),
    ));
    const plainTable = element("table", element("tbody", element("tr", element("td", text("纯表格")))));
    const blocks = harness(element("div", coloredTable, plainTable)).documentBlocks();
    expect(blocks[0]).toEqual({
      kind: "table",
      rows: [["列一", "彩色"], ["普通", "第二格"]],
      rowRuns: [[null, [{ text: "彩色", color: "#73d13d" }]], [null, null]],
      heights: [null, null],
    });
    expect(blocks[1]).toEqual({ kind: "table", rows: [["纯表格"]], rowRuns: undefined, heights: [null] });
  });
});
