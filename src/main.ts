import "./styles.css";
import { blockText } from "./lib/block-text";
import { looksLikeMarkdownTable, parseMarkdownTable } from "./lib/markdown-table";
import { findWordOccurrences } from "./lib/word-highlight";
import { outlineGroupAnchors, outlineRulePositions } from "./lib/outline-groups";
import { DocumentSaveState, documentWindowTitle } from "./lib/document-save-state";
import { documentStatusLabel, type DocumentStatusKind } from "./lib/document-state";
import { editorCaretTarget, resolveTextPosition } from "./lib/caret-position";
import { matchHeadingIndex, normalizeViewKey, parseViewState, type DocumentViewState, type HeadingIdentity } from "./lib/view-state";
import { COLOR_PALETTE, normalizeHexColor, orderedPalette, parseColorUsage, recordColorUsage, type ColorUsage } from "./lib/text-color";

// 行内文本片段：带颜色的文字按片段保存进 DOCX，不带颜色的区块不产生 runs。
type TextRun = { text: string; color?: string };
type TextBlock = { kind: "heading" | "paragraph"; level: number; text: string; runs?: TextRun[] };
type TableBlock = { kind: "table"; rows: string[][]; rowRuns?: (TextRun[] | null)[][]; widths?: number[]; heights?: (number | null)[] };
type ListBlock = { kind: "list"; ordered: boolean; items: string[]; itemRuns?: (TextRun[] | null)[] };
type CodeBlock = { kind: "code"; text: string };
type EditorBlock = TextBlock | TableBlock | ListBlock | CodeBlock;
type PageSize = { widthMm: number; heightMm: number };
type NativeBridge = { openDocx: () => Promise<string>; openDocxAtPath: (path: string) => Promise<string>; openDocxInNewWindow: () => Promise<string>; initialDocumentPath: () => Promise<string>; setWindowTitle: (path: string, isDirty: boolean) => Promise<void>; saveDocx: (payload: string, destinationPath: string) => Promise<string>; runtimeStats: () => Promise<string>; cleanupGlobalResources: () => Promise<string> };
type OutlineItem = { heading: HTMLElement; level: number; index: number; text: string };
type TableResizeState = { mode: "column" | "row"; table: HTMLTableElement; index: number; edge: "left" | "right" | "top" | "bottom"; startX: number; startY: number; sizes: number[] };

const draftKey = "light-docx-draft-v3";
const colorUsageKey = "light-docx-color-usage-v1";
const editor = document.querySelector<HTMLElement>("#editor");
const outline = document.querySelector<HTMLElement>("#outline");
const secondaryOutline = document.querySelector<HTMLElement>("#secondary-outline");
const outlineCount = document.querySelector<HTMLElement>("#outline-count");
const wordCount = document.querySelector<HTMLElement>("#word-count");
const documentStatus = document.querySelector<HTMLElement>("#document-status");
const documentState = document.querySelector<HTMLElement>("#document-state");
const monitorState = document.querySelector<HTMLElement>("#monitor-state");
const styleSelector = document.querySelector<HTMLSelectElement>("#style-selector");
const primaryMin = document.querySelector<HTMLSelectElement>("#primary-min");
const primaryMax = document.querySelector<HTMLSelectElement>("#primary-max");
const secondaryMin = document.querySelector<HTMLSelectElement>("#secondary-min");
const secondaryMax = document.querySelector<HTMLSelectElement>("#secondary-max");
const navigationScopeToggle = document.querySelector<HTMLButtonElement>("#nav-scope-toggle");
const secondaryCaption = document.querySelector<HTMLElement>("#secondary-caption");
const pagePreset = document.querySelector<HTMLSelectElement>("#page-preset");
const pageFields = document.querySelector<HTMLElement>("#page-custom-fields");
const pageWidth = document.querySelector<HTMLInputElement>("#page-width");
const pageHeight = document.querySelector<HTMLInputElement>("#page-height");
const editorStage = document.querySelector<HTMLElement>(".editor-stage");
const bodyFoldToggle = document.querySelector<HTMLButtonElement>("#body-fold-toggle");
const workspace = document.querySelector<HTMLElement>(".workspace");
const navigationToggle = document.querySelector<HTMLButtonElement>("#navigation-toggle");
const findReplaceToggle = document.querySelector<HTMLButtonElement>("#find-replace-toggle");
const findReplacePanel = document.querySelector<HTMLElement>("#find-replace-panel");
const findText = document.querySelector<HTMLInputElement>("#find-text");
const replaceText = document.querySelector<HTMLInputElement>("#replace-text");
const tableToggle = document.querySelector<HTMLButtonElement>("#table-toggle");
const tablePanel = document.querySelector<HTMLElement>("#table-panel");
const tableRowsInput = document.querySelector<HTMLInputElement>("#table-rows");
const tableColumnsInput = document.querySelector<HTMLInputElement>("#table-columns");
const tableInsert = document.querySelector<HTMLButtonElement>("#table-insert");
const tableRowAbove = document.querySelector<HTMLButtonElement>("#table-row-above");
const tableRowBelow = document.querySelector<HTMLButtonElement>("#table-row-below");
const tableColumnLeft = document.querySelector<HTMLButtonElement>("#table-column-left");
const tableColumnRight = document.querySelector<HTMLButtonElement>("#table-column-right");
const tableRowRemove = document.querySelector<HTMLButtonElement>("#table-row-remove");
const tableColumnRemove = document.querySelector<HTMLButtonElement>("#table-column-remove");
const tableDelete = document.querySelector<HTMLButtonElement>("#table-delete");
const tableMarkdown = document.querySelector<HTMLTextAreaElement>("#table-markdown");
const tableMarkdownInsert = document.querySelector<HTMLButtonElement>("#table-markdown-insert");
const colorToggle = document.querySelector<HTMLButtonElement>("#color-toggle");
const colorPanel = document.querySelector<HTMLElement>("#color-panel");

let primaryRange = { min: 1, max: 3 };
let secondaryRange = { min: 4, max: 6 };
let scopeNavigationToActiveHeading = false;
let activePrimary: HTMLElement | null = null;
let activeHeading: HTMLElement | null = null;
let page: PageSize = { widthMm: 210, heightMm: 297 };
let allBodyCollapsed = false;
const globallyExpandedSections = new Set<HTMLElement>();
let saveTimer: number | undefined;
let viewStateTimer: number | undefined;
let documentZoom = 1;
let documentPath: string | null = null;
const documentSaveState = new DocumentSaveState();
let saveInProgress = false;
let fileOperationInProgress = false;
let receivedResourceHeartbeat = false;
let lastEditorSelection: Range | null = null;
let applyingStyle = false;
let colorUsage: ColorUsage = {};
let draggedOutlineItem: OutlineItem | null = null;
let activeFindRange: Range | null = null;
let navigationCollapsed = false;
let tableResize: TableResizeState | null = null;
const navigationPanel = document.querySelector<HTMLElement>(".navigation-panel");
const navDivider = document.querySelector<HTMLElement>("#nav-divider");
const panelFooter = document.querySelector<HTMLElement>(".panel-footer");
let navSplit = 0.54; // 主导航占主、次导航可用高度（不含分隔条与底栏）的比例
let navDragging = false;

// Word documents in the wild often use a pair of non-breaking spaces as a
// visual line separator.  Keep a single NBSP as an ordinary space, but turn a
// separator pair (including the normal spaces between it) into a real line
// break before the content reaches the browser.
function normalizeImportedText(text: string): string {
  return text.replace(/\r\n?/g, "\n").replace(/\u00a0(?:[ \t]*\u00a0)+/g, "\n").replace(/\u00a0/g, " ");
}

function findRanges(query: string): Range[] {
  if (!editor || !query) return [];
  const needle = query.toLocaleLowerCase();
  const walker = document.createTreeWalker(editor, NodeFilter.SHOW_TEXT);
  const ranges: Range[] = [];
  let node: Text | null;
  while ((node = walker.nextNode() as Text | null)) {
    const text = node.data;
    const normalized = text.toLocaleLowerCase();
    let start = 0;
    while (start < normalized.length) {
      const match = normalized.indexOf(needle, start);
      if (match < 0) break;
      const range = document.createRange();
      range.setStart(node, match);
      range.setEnd(node, match + query.length);
      ranges.push(range);
      start = match + query.length;
    }
  }
  return ranges;
}
function sameRange(left: Range | null, right: Range): boolean { return !!left && left.startContainer === right.startContainer && left.startOffset === right.startOffset && left.endContainer === right.endContainer && left.endOffset === right.endOffset; }
function selectFindRange(range: Range): void {
  const selection = window.getSelection();
  selection?.removeAllRanges();
  selection?.addRange(range);
  activeFindRange = range.cloneRange();
  rememberEditorSelection();
  syncStyleSelectorToCursor();
  if (editorStage) {
    const stage = editorStage.getBoundingClientRect();
    const match = range.getBoundingClientRect();
    editorStage.scrollTo({ top: Math.max(0, editorStage.scrollTop + match.top - stage.top - stage.height / 2), behavior: "smooth" });
  }
}
function findMatch(backwards = false): void {
  const query = findText?.value ?? "";
  const ranges = findRanges(query);
  if (!query) return setStatus("请输入查找文本");
  if (!ranges.length) { activeFindRange = null; return setStatus("未找到匹配内容"); }
  const current = ranges.findIndex((range) => sameRange(activeFindRange, range));
  const index = current < 0 ? (backwards ? ranges.length - 1 : 0) : (current + (backwards ? -1 : 1) + ranges.length) % ranges.length;
  selectFindRange(ranges[index]);
  setStatus(`${index + 1}/${ranges.length} 处匹配`);
}
function replaceCurrentMatch(): void {
  const query = findText?.value ?? "";
  if (!query) return setStatus("请输入查找文本");
  const range = activeFindRange && findRanges(query).find((candidate) => sameRange(activeFindRange, candidate));
  if (!range) { findMatch(); return; }
  const replacement = document.createTextNode(replaceText?.value ?? "");
  range.deleteContents();
  range.insertNode(replacement);
  activeFindRange = null;
  refresh();
  findMatch();
}
function replaceAllMatches(): void {
  const query = findText?.value ?? "";
  if (!editor || !query) return setStatus("请输入查找文本");
  const needle = query.toLocaleLowerCase();
  const replacement = replaceText?.value ?? "";
  const walker = document.createTreeWalker(editor, NodeFilter.SHOW_TEXT);
  const nodes: Text[] = [];
  let node: Text | null;
  while ((node = walker.nextNode() as Text | null)) nodes.push(node);
  let count = 0;
  nodes.forEach((textNode) => {
    const original = textNode.data;
    const normalized = original.toLocaleLowerCase();
    let cursor = 0;
    let match = normalized.indexOf(needle, cursor);
    if (match < 0) return;
    let next = "";
    while (match >= 0) { next += original.slice(cursor, match) + replacement; cursor = match + query.length; count += 1; match = normalized.indexOf(needle, cursor); }
    textNode.data = next + original.slice(cursor);
  });
  activeFindRange = null;
  refresh();
  setStatus(count ? `已替换 ${count} 处` : "未找到匹配内容");
}

function nativeBridge(): NativeBridge | undefined {
  const hosts = (window as Window & { chrome?: { webview?: { hostObjects?: { nativeBridge?: NativeBridge; sync?: { nativeBridge?: NativeBridge } } } } }).chrome?.webview?.hostObjects;
  return hosts?.nativeBridge ?? hosts?.sync?.nativeBridge;
}

function setStatus(text: string): void { if (documentStatus) documentStatus.textContent = text; }
function setDocumentState(kind: DocumentStatusKind): void {
  if (!documentState) return;
  documentState.textContent = documentStatusLabel(kind);
  documentState.dataset.state = kind;
}
function setDocumentWindowTitle(): void {
  const title = documentWindowTitle(documentPath, documentSaveState.isDirty);
  if (document.title === title) return;
  document.title = title;
  const pending = nativeBridge()?.setWindowTitle(documentPath ?? "", documentSaveState.isDirty);
  void pending?.catch(() => setStatus("窗口标题更新失败"));
}
function documentSnapshot(): string {
  // Use stored dimensions, not rendered rectangles: zooming or folding a
  // table must not turn a clean document into an unsaved one.
  return JSON.stringify({ blocks: documentBlocks(), page });
}
function updateDocumentSaveState(): void {
  documentSaveState.update(documentSnapshot());
  // Keep "saving" visible until the writer finishes, even if the user types.
  if (!saveInProgress) setDocumentState(documentSaveState.isDirty ? "dirty" : "saved");
  setDocumentWindowTitle();
}
function resetDocumentSaveState(): void {
  documentSaveState.reset(documentSnapshot());
  setDocumentState("saved");
  setDocumentWindowTitle();
}
function draftStatus(): void { setStatus("草稿已保存"); }
function headingLevel(element: Element): number { return /^H[1-6]$/.test(element.tagName) ? Number(element.tagName.slice(1)) : 0; }
// 行内后代上的这些属性会盖住区块的正文/标题呈现，导致切换成功却看起来没变。
// color 不在其中：正文颜色是用户显式设置的内容，切换样式时必须保留。
const PRESENTATION_STYLE_PROPERTIES = ["font-size", "font-weight", "letter-spacing", "line-height"];
function stripPresentationalStyles(root: HTMLElement): void {
  const elements = [root, ...root.querySelectorAll<HTMLElement>("*")];
  elements.forEach((element) => {
    if (!element.hasAttribute("style")) return;
    PRESENTATION_STYLE_PROPERTIES.forEach((property) => element.style.removeProperty(property));
    if (!element.getAttribute("style")) element.removeAttribute("style");
  });
}
function allOutlineItems(): OutlineItem[] { return editor ? [...editor.children].map((node, index) => ({ heading: node as HTMLElement, index, level: headingLevel(node), text: node.textContent?.trim() ?? "" })).filter((item) => item.level > 0 && item.text) : []; }
function normalizeHeadingPresentation(): void {
  if (!editor) return;
  [...editor.children].forEach((node) => {
    const block = node as HTMLElement;
    const level = headingLevel(block);
    if (!level) {
      delete block.dataset.headingLevel;
      // formatBlock can change an Hn back to P while retaining direct styles
      // from its former heading.  A paragraph has one fixed presentation, so
      // remove those leftovers before the draft is persisted again.
      ["color", "font-size", "font-weight", "letter-spacing", "line-height", "margin"].forEach((property) => block.style.removeProperty(property));
      return;
    }
    block.dataset.headingLevel = String(level);
    block.style.removeProperty("color");
    block.style.removeProperty("font-size");
    block.style.removeProperty("font-weight");
    block.style.removeProperty("letter-spacing");
  });
}
/** 元素自身声明的文字颜色；execCommand 会产出 <font color> 或内联 style 两种形式。 */
function inlineColorOf(element: HTMLElement): string | null {
  const styleColor = normalizeHexColor(element.style?.color ?? "");
  if (styleColor) return styleColor;
  if (element.tagName.toLowerCase() === "font") return normalizeHexColor(element.getAttribute("color") ?? "");
  return null;
}
/** 把区块内的文本按颜色切成片段（相邻同色合并），<br> 记作换行。 */
function colorRuns(block: HTMLElement): TextRun[] {
  const runs: TextRun[] = [];
  const push = (text: string, color: string | null): void => {
    if (!text) return;
    const last = runs[runs.length - 1];
    if (last && (last.color ?? null) === color) { last.text += text; return; }
    runs.push(color ? { text, color } : { text });
  };
  const visit = (node: Node, inherited: string | null): void => {
    if (node.nodeType === Node.TEXT_NODE) { push(node.nodeValue ?? "", inherited); return; }
    if (!(node instanceof HTMLElement)) return;
    if (node.tagName.toLowerCase() === "br") { push("\n", inherited); return; }
    const color = inlineColorOf(node) ?? inherited;
    [...node.childNodes].forEach((child) => visit(child, color));
  };
  visit(block, inlineColorOf(block));
  return runs;
}
function runsForBlock(block: HTMLElement, text: string): TextRun[] | null {
  const runs = colorRuns(block);
  if (!runs.some((run) => run.color)) return null;
  // 片段文字必须与区块文字完全一致，否则宁可退回纯文本也不能让内容变形。
  return runs.map((run) => run.text).join("") === text ? runs : null;
}
/** 按片段还原彩色文本；片段与文字不匹配时退回纯文本。 */
function appendRuns(element: HTMLElement, text: string, runs?: (TextRun | null)[] | null): void {
  const normalized = runs?.map((run) => ({ text: normalizeImportedText(run?.text ?? ""), color: normalizeHexColor(run?.color ?? "") ?? undefined }));
  if (!normalized || normalized.map((run) => run.text).join("") !== text) { element.textContent = text; return; }
  normalized.forEach((run) => {
    if (!run.text) return;
    if (!run.color) { element.append(document.createTextNode(run.text)); return; }
    const span = document.createElement("span");
    span.style.color = run.color;
    span.textContent = run.text;
    element.append(span);
  });
}
function documentBlocks(): EditorBlock[] {
  if (!editor) return [];
  return [...editor.childNodes].flatMap((node): EditorBlock[] => {
    // Chromium can put the first typed line directly under an empty editor.
    if (node.nodeType === Node.TEXT_NODE) return node.textContent ? [{ kind: "paragraph", level: 0, text: node.textContent }] : [];
    if (!(node instanceof HTMLElement)) return [];
    const tag = node.tagName.toLowerCase();
    if (tag === "table") {
      const table = node as HTMLTableElement;
      const cellsPerRow = [...table.querySelectorAll("tr")].map((row) => [...row.querySelectorAll<HTMLElement>("th,td")]);
      const rows = cellsPerRow.map((cells) => cells.map((cell) => blockText(cell)));
      const rowRuns = cellsPerRow.map((cells, rowIndex) => cells.map((cell, columnIndex) => runsForBlock(cell, rows[rowIndex][columnIndex])));
      const columnWidths = table.rows[0] ? Array.from(table.rows[0].cells, (cell) => parseFloat(cell.style.width) || 0) : [];
      // Unspecified widths are left to the DOCX writer's default table layout.
      // Rendered rectangles are affected by zoom and become zero when folded.
      const widths = columnWidths.length && columnWidths.every((width) => width > 0) ? columnWidths : undefined;
      const heights = Array.from(table.rows, (row) => (row.dataset.userHeight === "1" ? parseFloat(row.style.height) || null : null));
      return [{ kind: "table", rows, rowRuns: rowRuns.some((cells) => cells.some((runs) => runs)) ? rowRuns : undefined, widths, heights }];
    }
    if (tag === "ul" || tag === "ol") {
      const items = [...node.querySelectorAll<HTMLElement>(":scope > li")];
      const texts = items.map((item) => blockText(item));
      const itemRuns = items.map((item, index) => runsForBlock(item, texts[index]));
      return [{ kind: "list", ordered: tag === "ol", items: texts, itemRuns: itemRuns.some((runs) => runs) ? itemRuns : undefined }];
    }
    if (/^h[1-6]$/.test(tag)) {
      const text = blockText(node);
      return [{ kind: "heading", level: Number(tag.slice(1)), text, runs: runsForBlock(node, text) ?? undefined }];
    }
    if (tag === "div" && node.classList.contains("code-block")) {
      const lines = [...node.querySelectorAll<HTMLTextAreaElement>(".code-editor")].map((editor) => editor.value ?? "");
      return [{ kind: "code", text: lines.join("\n") }];
    }
    const text = blockText(node);
    return [{ kind: "paragraph", level: 0, text, runs: runsForBlock(node, text) ?? undefined }];
  });
}
function persistDraft(): void { if (!editor) return; localStorage.setItem(draftKey, JSON.stringify({ html: editor.innerHTML, page, documentZoom, documentPath, navigationCollapsed, navSplit })); draftStatus(); }
function scheduleSave(): void { updateDocumentSaveState(); window.clearTimeout(saveTimer); saveTimer = window.setTimeout(persistDraft, 450); }
function restoreDraft(): void {
  if (!editor) return;
  try {
    const saved = JSON.parse(localStorage.getItem(draftKey) ?? "null") as { page?: PageSize; documentZoom?: number; navigationCollapsed?: boolean; navSplit?: number } | null;
    // A new app window must always start as a blank document.  Retain only
    // harmless interface preferences, never the previous document or path.
    if (saved?.page) page = saved.page;
    if (saved?.documentZoom) documentZoom = Math.max(.6, Math.min(1.8, saved.documentZoom));
    navigationCollapsed = saved?.navigationCollapsed === true;
    if (typeof saved?.navSplit === "number") navSplit = Math.min(.85, Math.max(.15, saved.navSplit));
  } catch { localStorage.removeItem(draftKey); }
}
function headingIdentity(element: HTMLElement | null, children: HTMLElement[]): HeadingIdentity | undefined {
  if (!element) return undefined;
  const index = children.indexOf(element);
  if (index < 0) return undefined;
  return { index, level: headingLevel(element), text: element.textContent?.trim() ?? "" };
}
function saveViewState(): void {
  if (!editor || !documentPath) return;
  try {
    const children = [...editor.children] as HTMLElement[];
    const state: DocumentViewState = {
      heading: headingIdentity(activeHeading, children),
      scrollTop: editorStage?.scrollTop ?? 0,
      allBodyCollapsed,
      collapsedSections: children
        .filter((child) => headingLevel(child) > 0 && child.classList.contains("section-collapsed"))
        .map((child) => headingIdentity(child, children))
        .filter((identity): identity is HeadingIdentity => !!identity),
    };
    localStorage.setItem(normalizeViewKey(documentPath), JSON.stringify(state));
  } catch { /* 存储不可用时忽略，不影响阅读 */ }
}
function scheduleViewStateSave(): void {
  window.clearTimeout(viewStateTimer);
  viewStateTimer = window.setTimeout(saveViewState, 500);
}
function restoreDocumentViewState(): void {
  if (!editor) return;
  const stored = documentPath ? parseViewState(localStorage.getItem(normalizeViewKey(documentPath))) : null;
  if (!stored) {
    editorStage?.scrollTo({ top: 0 });
    return;
  }
  const children = [...editor.children] as HTMLElement[];
  const headings: HeadingIdentity[] = [];
  children.forEach((child, index) => { if (headingLevel(child) > 0) headings.push({ index, level: headingLevel(child), text: child.textContent?.trim() ?? "" }); });
  const activeIndex = matchHeadingIndex(headings, stored.heading);
  if (activeIndex !== null) {
    activeHeading = children[activeIndex] ?? null;
    activePrimary = activeHeading;
  }
  allBodyCollapsed = stored.allBodyCollapsed === true;
  (stored.collapsedSections ?? []).forEach((identity) => {
    const index = matchHeadingIndex(headings, identity);
    if (index !== null) children[index]?.classList.add("section-collapsed");
  });
  applyBodyFolding();
  syncBodyFoldToggle();
  refreshNavigation();
  const scrollTop = stored.scrollTop ?? 0;
  window.requestAnimationFrame(() => {
    if (!editorStage) return;
    editorStage.scrollTop = Math.min(scrollTop, Math.max(0, editorStage.scrollHeight - editorStage.clientHeight));
  });
}
function updateWordCount(): void { if (wordCount) wordCount.textContent = `${editor?.innerText.trim().length ?? 0} 字`; }

function fillLevelSelect(select: HTMLSelectElement | null, selected: number): void { if (!select) return; select.replaceChildren(...[1,2,3,4,5,6].map((level) => { const option = document.createElement("option"); option.value = String(level); option.textContent = `第 ${level} 级`; option.selected = level === selected; return option; })); }
function syncRangeControls(): void {
  if (primaryRange.max < primaryRange.min) primaryRange.max = primaryRange.min;
  if (secondaryRange.max < secondaryRange.min) secondaryRange.max = secondaryRange.min;
  fillLevelSelect(primaryMin, primaryRange.min); fillLevelSelect(primaryMax, primaryRange.max);
  fillLevelSelect(secondaryMin, secondaryRange.min); fillLevelSelect(secondaryMax, secondaryRange.max);
  if (navigationScopeToggle) { navigationScopeToggle.setAttribute("aria-pressed", String(scopeNavigationToActiveHeading)); navigationScopeToggle.classList.toggle("is-active", scopeNavigationToActiveHeading); navigationScopeToggle.textContent = `仅显示当前分支：${scopeNavigationToActiveHeading ? "开" : "关"}`; }
  if (secondaryCaption) secondaryCaption.textContent = `${secondaryRange.min}–${secondaryRange.max} 级`;
}
function sectionEnd(items: OutlineItem[], anchor: OutlineItem): number { const next = items.find((item) => item.index > anchor.index && item.level <= anchor.level); return next?.index ?? Number.POSITIVE_INFINITY; }
function moveOutlineSection(moving: OutlineItem, target: OutlineItem, insertBefore: boolean): void {
  if (!editor || moving.heading === target.heading) return;
  const items = allOutlineItems();
  const currentMoving = items.find((item) => item.heading === moving.heading);
  const currentTarget = items.find((item) => item.heading === target.heading);
  if (!currentMoving || !currentTarget) return;
  const children = [...editor.children] as HTMLElement[];
  const start = currentMoving.index;
  const end = Math.min(children.length, sectionEnd(items, currentMoving));
  let insertion = insertBefore ? currentTarget.index : Math.min(children.length, sectionEnd(items, currentTarget));
  // Dropping onto a heading inside the dragged section has no unambiguous
  // position, so leave the document unchanged.
  if (insertion >= start && insertion <= end) return;
  const movingNodes = children.slice(start, end);
  movingNodes.forEach((node) => node.remove());
  if (insertion > end) insertion -= movingNodes.length;
  const reference = editor.children[insertion] ?? null;
  const fragment = document.createDocumentFragment();
  movingNodes.forEach((node) => fragment.append(node));
  editor.insertBefore(fragment, reference);
  refresh();
}
function renderOutline(container: HTMLElement | null, items: OutlineItem[], active: HTMLElement | null, onClick: (item: OutlineItem) => void, empty: string): void {
  if (!container) return;
  const previousScrollTop = container.scrollTop;
  container.replaceChildren();
  if (!items.length) { const note = document.createElement("p"); note.className = "outline-empty"; note.textContent = empty; container.append(note); container.scrollTop = previousScrollTop; return; }
  const baseLevel = Math.min(...items.map((item) => item.level));
  items.forEach((item) => { const button = document.createElement("button"); button.type = "button"; button.draggable = true; button.className = "outline-item"; button.title = "拖动以调整正文位置"; button.classList.toggle("is-active", item.heading === active); const level = document.createElement("span"); level.className = "level-chip"; level.textContent = `L${item.level}`; const text = document.createElement("span"); text.className = "outline-text"; text.style.setProperty("--outline-indent", `${Math.max(0, item.level - baseLevel) * 13}px`); text.textContent = item.text; button.append(level, text); button.addEventListener("click", () => onClick(item)); button.addEventListener("dragstart", (event) => { draggedOutlineItem = item; event.dataTransfer?.setData("text/plain", item.text); event.dataTransfer?.setDragImage(button, 16, 12); button.classList.add("is-dragging"); }); button.addEventListener("dragend", () => { draggedOutlineItem = null; container.querySelectorAll(".drop-before,.drop-after,.is-dragging").forEach((element) => element.classList.remove("drop-before", "drop-after", "is-dragging")); }); button.addEventListener("dragover", (event) => { if (!draggedOutlineItem || draggedOutlineItem.heading === item.heading) return; event.preventDefault(); const before = event.clientY < button.getBoundingClientRect().top + button.getBoundingClientRect().height / 2; button.classList.toggle("drop-before", before); button.classList.toggle("drop-after", !before); }); button.addEventListener("dragleave", () => button.classList.remove("drop-before", "drop-after")); button.addEventListener("drop", (event) => { event.preventDefault(); const moving = draggedOutlineItem; draggedOutlineItem = null; container.querySelectorAll(".drop-before,.drop-after,.is-dragging").forEach((element) => element.classList.remove("drop-before", "drop-after", "is-dragging")); if (!moving) return; const before = event.clientY < button.getBoundingClientRect().top + button.getBoundingClientRect().height / 2; moveOutlineSection(moving, item, before); }); container.append(button); });
  container.scrollTop = previousScrollTop;
}

// 主导航隐藏了较浅的父级标题时，在每个父级分组的首尾补一道横线。
// 相邻两组共用同一条边界线：上一组的结束位置就是下一组的开始位置。
function applyOutlineGroupRules(container: HTMLElement | null, items: OutlineItem[], anchorOf: (item: OutlineItem) => number | null): void {
  if (!container || !items.length) return;
  const buttons = [...container.querySelectorAll<HTMLElement>(".outline-item")];
  if (buttons.length !== items.length) return;
  const createRule = () => {
    const rule = document.createElement("div");
    rule.className = "outline-rule";
    rule.setAttribute("role", "separator");
    rule.setAttribute("aria-orientation", "horizontal");
    return rule;
  };
  const previousScrollTop = container.scrollTop;
  outlineRulePositions(items.map(anchorOf)).forEach((position) => {
    container.insertBefore(createRule(), buttons[position] ?? null);
  });
  container.scrollTop = previousScrollTop;
}

function isInActiveBranch(items: OutlineItem[], item: OutlineItem): boolean {
  if (!scopeNavigationToActiveHeading || !activeHeading) return true;
  const anchor = items.find((candidate) => candidate.heading === activeHeading);
  if (!anchor) return true;
  const isCurrentBranch = item.index >= anchor.index && item.index < sectionEnd(items, anchor);
  const isAncestor = item.index < anchor.index && item.level < anchor.level && sectionEnd(items, item) > anchor.index;
  return isCurrentBranch || isAncestor;
}
function scrollHeadingVertically(heading: HTMLElement): void {
  if (!editorStage) return;
  const stageBounds = editorStage.getBoundingClientRect();
  const headingBounds = heading.getBoundingClientRect();
  const centeredTop = editorStage.scrollTop + headingBounds.top - stageBounds.top - (editorStage.clientHeight - headingBounds.height) / 2;
  editorStage.scrollTo({ top: Math.max(0, centeredTop), behavior: "smooth" });
}
function focusHeading(item: OutlineItem): void {
  // 主导航只负责“选章节”：更新高亮与次导航内容，正文保持不动。
  activePrimary = item.heading;
  activeHeading = item.heading;
  editor?.querySelectorAll(".navigation-target").forEach((element) => element.classList.remove("navigation-target"));
  item.heading.classList.add("navigation-target");
  refreshNavigation();
  saveViewState();
}
function focusSecondaryHeading(item: OutlineItem): void {
  // 只有次导航点击才滚动正文到目标标题。
  editor?.querySelectorAll(".navigation-target").forEach((element) => element.classList.remove("navigation-target"));
  item.heading.classList.add("navigation-target");
  scrollHeadingVertically(item.heading);
  scheduleViewStateSave();
}
function clearNavigationTarget(): void { editor?.querySelectorAll(".navigation-target").forEach((element) => element.classList.remove("navigation-target")); }
function refreshNavigation(): void {
  const items = allOutlineItems();
  const primaryItems = items.filter((item) => item.level >= primaryRange.min && item.level <= primaryRange.max);
  if (!primaryItems.some((item) => item.heading === activePrimary)) activePrimary = primaryItems[0]?.heading ?? null;
  if (!activeHeading) activeHeading = activePrimary;
  let visiblePrimary = primaryItems;
  if (scopeNavigationToActiveHeading && activeHeading) visiblePrimary = primaryItems.filter((item) => isInActiveBranch(items, item));
  renderOutline(outline, visiblePrimary, activePrimary, focusHeading, "当前范围没有标题");
  // 主导航只显示较深的多级目录时，较浅的父级标题不会出现在列表里。
  // 按 min-1 级父级分组，在每组首尾画线，让被隐藏的层级边界仍然可辨。
  if (primaryRange.min >= 2 && primaryRange.max > primaryRange.min) {
    const groupAnchors = outlineGroupAnchors(items, primaryRange.min - 1);
    applyOutlineGroupRules(outline, visiblePrimary, (item) => groupAnchors.get(item.index) ?? null);
  }
  const active = items.find((item) => item.heading === activePrimary);
  const secondaryItems = active ? items.filter((item) => item.index > active.index && item.index < sectionEnd(items, active) && item.level >= secondaryRange.min && item.level <= secondaryRange.max) : [];
  renderOutline(secondaryOutline, secondaryItems, null, focusSecondaryHeading, active ? "当前标题下没有子标题" : "请先在主导航选择标题");
  if (outlineCount) outlineCount.textContent = String(items.length).padStart(2, "0");
}

function applyBodyFolding(): void {
  if (!editor) return;
  let currentTop: HTMLElement | null = null;
  const collapsedLevels: number[] = [];
  [...editor.children].forEach((node) => {
    const element = node as HTMLElement;
    const level = headingLevel(element);
    if (level) while (collapsedLevels.length && collapsedLevels.at(-1)! >= level) collapsedLevels.pop();
    const hiddenBySection = collapsedLevels.length > 0;
    if (level === 1) currentTop = element;
    const topSectionIsCollapsed = allBodyCollapsed && currentTop !== null && !globallyExpandedSections.has(currentTop);
    const hiddenByGlobalControl = topSectionIsCollapsed && element !== currentTop;
    element.classList.toggle("body-folded", hiddenBySection || hiddenByGlobalControl);
    if (level === 1) element.classList.toggle("globally-collapsed", topSectionIsCollapsed);
    if (!level) return;
    if (element.classList.contains("section-collapsed")) collapsedLevels.push(level);
  });
}
function syncBodyFoldToggle(): void {
  if (!bodyFoldToggle) return;
  bodyFoldToggle.textContent = allBodyCollapsed ? "展开全部正文" : "折叠全部正文";
  bodyFoldToggle.setAttribute("aria-pressed", String(allBodyCollapsed));
}
function syncNavigationToggle(): void {
  workspace?.classList.toggle("navigation-collapsed", navigationCollapsed);
  if (!navigationToggle) return;
  navigationToggle.textContent = navigationCollapsed ? "展开导航" : "收起导航";
  navigationToggle.setAttribute("aria-pressed", String(navigationCollapsed));
}

function applyNavSplit(): void {
  navigationPanel?.style.setProperty("--primary-nav-height", `${(navSplit * 100).toFixed(1)}%`);
  navigationPanel?.style.setProperty("--secondary-nav-height", `${((1 - navSplit) * 100).toFixed(1)}%`);
  navDivider?.setAttribute("aria-valuenow", String(Math.round(navSplit * 100)));
}

function navSplitFromPointer(clientY: number): void {
  if (!navigationPanel || !navDivider) return;
  const panelRect = navigationPanel.getBoundingClientRect();
  const dividerHeight = navDivider.getBoundingClientRect().height;
  const footerHeight = panelFooter?.getBoundingClientRect().height ?? 0;
  const usable = panelRect.height - footerHeight - dividerHeight;
  if (usable <= 8) return;
  navSplit = Math.min(.85, Math.max(.15, (clientY - panelRect.top) / usable));
  applyNavSplit();
}
function topLevelHeadingFor(element: HTMLElement): HTMLElement | null {
  if (!editor) return null;
  let topLevel: HTMLElement | null = null;
  for (const node of editor.children) {
    const candidate = node as HTMLElement;
    if (headingLevel(candidate) === 1) topLevel = candidate;
    if (candidate === element) return topLevel;
  }
  return null;
}
function applyPage(): void { if (!editor) return; editor.style.width = `${Math.round(page.widthMm * 96 / 25.4)}px`; editor.style.minHeight = `${Math.round(page.heightMm * 96 / 25.4)}px`; editor.style.setProperty("--document-zoom", String(documentZoom)); if (pageWidth) pageWidth.value = String(page.widthMm); if (pageHeight) pageHeight.value = String(page.heightMm); const preset = `${page.widthMm}x${page.heightMm}`; if (pagePreset) { pagePreset.value = [...pagePreset.options].some((option) => option.value === preset) ? preset : "custom"; } if (pageFields) pageFields.hidden = pagePreset?.value !== "custom"; fitTablesToBody(); }
function setPage(next: PageSize): void { page = { widthMm: Math.max(50, Math.min(1000, Number(next.widthMm) || 210)), heightMm: Math.max(50, Math.min(1000, Number(next.heightMm) || 297)) }; applyPage(); scheduleSave(); }
function bodyContentWidth(): number {
  if (!editor) return 0;
  const style = window.getComputedStyle(editor);
  const paddingX = (parseFloat(style.paddingLeft) || 0) + (parseFloat(style.paddingRight) || 0);
  return Math.max(0, editor.clientWidth - paddingX);
}
function fitTablesToBody(): void {
  if (!editor) return;
  const bodyWidth = bodyContentWidth();
  if (bodyWidth <= 0) return;
  editor.querySelectorAll(":scope > table").forEach((node) => {
    const table = node as HTMLTableElement;
    const firstRow = table.rows[0];
    if (!firstRow) return;
    const total = Array.from(firstRow.cells).reduce((sum, cell) => sum + cell.offsetWidth, 0);
    if (total <= bodyWidth) return;
    // Saved column widths wider than the current body are scaled down to the
    // actual text width, keeping every column's relative share.
    const ratio = bodyWidth / total;
    Array.from(firstRow.cells).forEach((cell, columnIndex) => {
      const width = Math.max(24, Math.round(cell.offsetWidth * ratio));
      Array.from(table.rows).forEach((row) => {
        if (row.cells[columnIndex]) row.cells[columnIndex].style.width = `${width}px`;
      });
    });
  });
}
function rememberEditorSelection(): void {
  const selection = window.getSelection();
  if (!editor || !selection?.rangeCount) return;
  const range = selection.getRangeAt(0);
  if (editor.contains(range.startContainer)) lastEditorSelection = range.cloneRange();
}
function currentEditorBlock(): HTMLElement | null {
  const selection = window.getSelection();
  if (!editor || !selection?.rangeCount) return null;
  let node: Node | null = selection.getRangeAt(0).startContainer;
  while (node && node.parentNode !== editor) node = node.parentNode;
  return node instanceof HTMLElement ? node : null;
}
function rememberedEditorBlock(): HTMLElement | null {
  // Toolbar panels steal focus, so the live selection may no longer be inside
  // the editor. Fall back to the last caret position remembered while the
  // editor was focused so inserts land next to the cursor instead of at the
  // end of the document.
  const selection = window.getSelection();
  const current = selection?.rangeCount ? selection.getRangeAt(0).startContainer : null;
  const start = current && editor?.contains(current) ? current : lastEditorSelection?.startContainer ?? null;
  if (!editor || !start || !editor.contains(start)) return null;
  let node: Node | null = start;
  while (node && node !== editor && node.parentNode !== editor) node = node.parentNode;
  return node instanceof HTMLElement && node !== editor ? node : null;
}
function editorBlockForNode(node: Node | null): HTMLElement | null {
  if (!editor) return null;
  const element = node instanceof Element ? node : node?.parentElement;
  const block = element?.closest("p,h1,h2,h3,h4,h5,h6");
  return block instanceof HTMLElement && block.parentElement === editor ? block : null;
}
const STYLEABLE_TAGS = ["p", "h1", "h2", "h3", "h4", "h5", "h6"];
type CaretPoint = { block: HTMLElement; offset: number };
function directEditorChild(node: Node | null): HTMLElement | null {
  if (!editor || !node) return null;
  let current: Node | null = node;
  while (current && current.parentNode !== editor) current = current.parentNode;
  return current instanceof HTMLElement && current !== editor ? current : null;
}
function textLength(node: Node): number {
  if (node.nodeType === Node.TEXT_NODE) return (node as Text).data.length;
  let total = 0;
  node.childNodes.forEach((child) => { total += textLength(child); });
  return total;
}
function textOffsetBefore(block: HTMLElement, node: Node, offset: number): number {
  let total = 0;
  let found = false;
  const visit = (current: Node): void => {
    if (found) return;
    if (current === node) {
      if (current.nodeType === Node.TEXT_NODE) total += offset;
      else for (let index = 0; index < offset && index < current.childNodes.length; index += 1) total += textLength(current.childNodes[index]);
      found = true;
      return;
    }
    if (current.nodeType === Node.TEXT_NODE) { total += (current as Text).data.length; return; }
    current.childNodes.forEach(visit);
  };
  block.childNodes.forEach(visit);
  return found ? total : textLength(block);
}
function caretFromRange(range: Range | null): CaretPoint | null {
  if (!editor || !range || !editor.contains(range.startContainer)) return null;
  // A collapsed caret can sit on the editor itself (Home key / click before
  // the first character). Map it onto the neighbouring block, otherwise
  // Range.intersectsNode finds no paragraph and the style change is a no-op.
  if (range.startContainer === editor) {
    const target = editorCaretTarget(editor.children.length, range.startOffset);
    if (!target) return null;
    const block = editor.children[target.index];
    if (!(block instanceof HTMLElement)) return null;
    return { block, offset: target.atEnd ? textLength(block) : 0 };
  }
  const block = directEditorChild(range.startContainer);
  return block ? { block, offset: textOffsetBefore(block, range.startContainer, range.startOffset) } : null;
}
function placeCaret(block: HTMLElement, offset: number): void {
  const nodes: Text[] = [];
  const walker = document.createTreeWalker(block, NodeFilter.SHOW_TEXT);
  let node: Text | null;
  while ((node = walker.nextNode() as Text | null)) nodes.push(node);
  const position = resolveTextPosition(nodes.map((text) => text.data.length), offset);
  const range = document.createRange();
  const textNode = nodes[position.index];
  if (textNode) { range.setStart(textNode, position.offset); range.collapse(true); }
  else { range.selectNodeContents(block); range.collapse(false); }
  const selection = window.getSelection();
  selection?.removeAllRanges();
  selection?.addRange(range);
  lastEditorSelection = range.cloneRange();
}
function syncStyleSelectorToCursor(fallbackBlock: HTMLElement | null = null): void {
  const block = currentEditorBlock() ?? fallbackBlock;
  if (!styleSelector || !block) return;
  if (block.classList.contains("code-block")) {
    styleSelector.value = "code";
    return;
  }
  const tag = block.tagName.toLowerCase();
  if (STYLEABLE_TAGS.includes(tag)) styleSelector.value = tag;
}
type StyleConversion = { block: HTMLElement; caretOffset?: number };
function convertBlockStyle(block: HTMLElement, targetStyle: string, range: Range | null): StyleConversion | null {
  const current = block.tagName.toLowerCase();
  if (!STYLEABLE_TAGS.includes(current) || !STYLEABLE_TAGS.includes(targetStyle)) return null;
  if (current === targetStyle) return { block };
  // A paragraph that holds several lines as literal newlines cannot be
  // converted with formatBlock (Chromium leaves the tag alone and eats the
  // newlines). Split it at the line containing the caret/selection instead, so
  // only that line becomes the heading.
  if (targetStyle !== "p" && block.childNodes.length === 1) {
    const textNode = block.firstChild;
    if (textNode?.nodeType === Node.TEXT_NODE) {
      const text = textNode.nodeValue ?? "";
      if (text.includes("\n")) {
        let start = 0;
        let end = text.length;
        if (range?.startContainer === textNode) start = range.startOffset;
        if (range?.endContainer === textNode) end = range.endOffset;
        const lineStart = (position: number): number => position <= 0 ? 0 : text.lastIndexOf("\n", position - 1) + 1;
        const lineEnd = (position: number): number => { const index = text.indexOf("\n", position); return index < 0 ? text.length : index; };
        const from = lineStart(start);
        const to = lineEnd(end);
        if (from > 0 || to < text.length) {
          const before = text.slice(0, from).replace(/\n$/, "");
          const selected = text.slice(from, to);
          const after = text.slice(to).replace(/^\n/, "");
          const beforeBlock = document.createElement("p");
          beforeBlock.textContent = before;
          const headingBlock = document.createElement(targetStyle);
          headingBlock.textContent = selected;
          const afterBlock = document.createElement("p");
          afterBlock.textContent = after;
          block.replaceWith(beforeBlock, headingBlock, afterBlock);
          return { block: headingBlock, caretOffset: Math.min(Math.max(0, start - from), selected.length) };
        }
      }
    }
  }
  const replacement = document.createElement(targetStyle);
  replacement.append(...block.childNodes);
  // 粘贴进来的富文本常在 span 上留下 font-size/color 等行内样式；不清掉的话
  // 新标签虽然已生效，文字仍按旧样式渲染，用户会以为样式切换失败。
  stripPresentationalStyles(replacement);
  block.replaceWith(replacement);
  return { block: replacement };
}
function setStyle(): void {
  if (!styleSelector || !editor) return;
  const targetStyle = styleSelector.value;
  if (targetStyle === "code") { convertToCodeBlock(); return; }
  if (!STYLEABLE_TAGS.includes(targetStyle)) return;
  // Remember the caret before the selector steals focus. Converting replaces
  // the block node, which invalidates the old range; without an explicit
  // restore point the browser collapses the selection to the line start.
  const live = window.getSelection();
  const liveRange = live?.rangeCount ? live.getRangeAt(0) : null;
  const savedRange = liveRange && editor.contains(liveRange.startContainer) ? liveRange.cloneRange() : lastEditorSelection?.cloneRange() ?? null;
  const caret = caretFromRange(savedRange);
  const blocks = savedRange && !savedRange.collapsed
    ? ([...editor.children] as HTMLElement[]).filter((child) => STYLEABLE_TAGS.includes(child.tagName.toLowerCase()) && savedRange.intersectsNode(child))
    : caret && STYLEABLE_TAGS.includes(caret.block.tagName.toLowerCase()) ? [caret.block] : [];
  if (!blocks.length) return;
  applyingStyle = true;
  try {
    editor.focus();
    if (savedRange) {
      const selection = window.getSelection();
      selection?.removeAllRanges();
      selection?.addRange(savedRange);
    }
    let caretAfterConversion: StyleConversion | null = null;
    blocks.forEach((block) => {
      const result = convertBlockStyle(block, targetStyle, savedRange);
      if (result && caret && block === caret.block) caretAfterConversion = result;
    });
    if (caret) {
      const conversion = caretAfterConversion as StyleConversion | null;
      if (conversion) placeCaret(conversion.block, conversion.caretOffset ?? caret.offset);
      else if (editor.contains(caret.block)) placeCaret(caret.block, caret.offset);
    }
    rememberEditorSelection();
    refresh();
  } finally {
    applyingStyle = false;
  }
  syncStyleSelectorToCursor();
}
function renderStyleSelector(): void { if (!styleSelector) return; styleSelector.replaceChildren(...[["p","正文"],["h1","一级标题"],["h2","二级标题"],["h3","三级标题"],["h4","四级标题"],["h5","五级标题"],["h6","六级标题"],["code","代码"]].map(([value, label]) => { const option = document.createElement("option"); option.value = value; option.textContent = label; return option; })); }

// ---- 文本颜色 ----
function restoreEditorSelection(): void {
  const range = lastEditorSelection?.cloneRange() ?? null;
  if (!editor || !range || !editor.contains(range.startContainer)) return;
  const selection = window.getSelection();
  selection?.removeAllRanges();
  selection?.addRange(range);
}
function saveColorUsage(): void {
  try { localStorage.setItem(colorUsageKey, JSON.stringify(colorUsage)); } catch { /* 存储不可用时只影响排序 */ }
}
function clearTextColor(): void {
  // removeFormat 会一并清掉加粗/斜体/下划线；只把选区里原本有的格式补回来，
  // 这样“默认颜色”只取消颜色，不动其它格式。
  const keep = (["bold", "italic", "underline"] as const).filter((command) => document.queryCommandState(command));
  document.execCommand("removeFormat", false);
  keep.forEach((command) => document.execCommand(command, false));
}
function applyTextColor(color: string): void {
  if (!editor) return;
  const target = normalizeHexColor(color);
  if (color && !target) return;
  if (!lastEditorSelection || !editor.contains(lastEditorSelection.startContainer)) {
    setStatus("请先在正文中选择要着色的文字");
    return;
  }
  editor.focus();
  restoreEditorSelection();
  if (target) {
    document.execCommand("foreColor", false, target);
    colorUsage = recordColorUsage(colorUsage, target);
    saveColorUsage();
  } else {
    clearTextColor();
  }
  rememberEditorSelection();
  renderColorPalette();
  closeColorPanel();
  refresh();
}
function closeColorPanel(): void {
  if (!colorPanel) return;
  colorPanel.hidden = true;
  colorToggle?.setAttribute("aria-expanded", "false");
}
function renderColorPalette(): void {
  if (!colorPanel) return;
  const swatch = (label: string, color: string | null): HTMLButtonElement => {
    const button = document.createElement("button");
    button.type = "button";
    button.className = "color-swatch";
    button.title = color ? `文本颜色：${label}` : "清除文本颜色";
    const dot = document.createElement("span");
    dot.className = "color-dot";
    if (color) dot.style.background = color;
    else button.classList.add("is-default");
    const name = document.createElement("span");
    name.textContent = label;
    button.append(dot, name);
    button.addEventListener("click", () => applyTextColor(color ?? ""));
    return button;
  };
  const entries = orderedPalette(COLOR_PALETTE, colorUsage);
  colorPanel.replaceChildren(swatch("默认", null), ...entries.map((entry) => swatch(entry.label, entry.value)));
}
function createTable(rows: string[][], widths?: number[], heights?: (number | null)[], rowRuns?: (TextRun[] | null)[][]): HTMLTableElement {
  const table = document.createElement("table");
  const body = document.createElement("tbody");
  rows.forEach((row, rowIndex) => {
    const tr = document.createElement("tr");
    // Rows stay content-driven: CSS gives empty cells a body-line minimum, and
    // rows with an explicit saved height keep it as a user-set size.
    const height = heights?.[rowIndex];
    if (typeof height === "number" && height > 0) {
      tr.style.height = `${height}px`;
      tr.dataset.userHeight = "1";
    }
    row.forEach((value, columnIndex) => {
      const cell = document.createElement("td");
      if (widths?.[columnIndex]) cell.style.width = `${widths[columnIndex]}px`;
      appendRuns(cell, value, rowRuns?.[rowIndex]?.[columnIndex]);
      tr.append(cell);
    });
    body.append(tr);
  });
  table.append(body);
  return table;
}
function createList(ordered: boolean, items: string[], itemRuns?: (TextRun[] | null)[]): HTMLElement {
  const list = document.createElement(ordered ? "ol" : "ul");
  items.forEach((value, index) => {
    const item = document.createElement("li");
    appendRuns(item, normalizeImportedText(value), itemRuns?.[index]);
    list.append(item);
  });
  return list;
}

function tableResizeHit(event: MouseEvent): { mode: "column" | "row"; table: HTMLTableElement; index: number; edge: "left" | "right" | "top" | "bottom"; cell: HTMLTableCellElement; row: HTMLTableRowElement } | null {
  if (!editor) return null;
  const target = event.target instanceof Element ? event.target.closest("table") : null;
  if (!target || !editor.contains(target)) return null;
  const element = event.target instanceof Element ? event.target : null;
  const cell = element?.closest("td,th");
  if (!(cell instanceof HTMLTableCellElement)) return null;
  const row = cell.closest("tr");
  if (!row) return null;
  const rect = cell.getBoundingClientRect();
  const dx = event.clientX - rect.left;
  const dy = event.clientY - rect.top;
  const threshold = 5;
  const columnIndex = Array.from(row.cells).indexOf(cell);
  const rowIndex = Array.from(target.rows).indexOf(row);
  if (dx <= threshold) return { mode: "column", table: target, index: columnIndex, edge: "left", cell, row };
  if (rect.width - dx <= threshold) return { mode: "column", table: target, index: columnIndex, edge: "right", cell, row };
  if (dy <= threshold) return { mode: "row", table: target, index: rowIndex, edge: "top", cell, row };
  if (rect.height - dy <= threshold) return { mode: "row", table: target, index: rowIndex, edge: "bottom", cell, row };
  return null;
}
function applyTableResize(event: MouseEvent): void {
  if (!tableResize) return;
  const { mode, table, index, edge, startX, startY, sizes } = tableResize;
  const delta = mode === "column" ? event.clientX - startX : event.clientY - startY;
  // Only the two columns/rows next to the dragged border change: the one on
  // the left/top grows and the one on the right/bottom shrinks by the same
  // amount, so every other border stays exactly where it was.
  const first = edge === "right" || edge === "bottom" ? index : index - 1;
  const second = first + 1;
  if (first < 0 || second >= sizes.length) return;
  const minimum = mode === "column" ? 24 : 16;
  const firstSize = Math.max(minimum, Math.round(sizes[first] + delta));
  const secondSize = Math.max(minimum, Math.round(sizes[second] - delta));
  if (mode === "column") {
    Array.from(table.rows).forEach((row) => {
      if (row.cells[first]) row.cells[first].style.width = `${firstSize}px`;
      if (row.cells[second]) row.cells[second].style.width = `${secondSize}px`;
    });
    return;
  }
  if (table.rows[first]) {
    table.rows[first].style.height = `${firstSize}px`;
    table.rows[first].dataset.userHeight = "1";
  }
  if (table.rows[second]) {
    table.rows[second].style.height = `${secondSize}px`;
    table.rows[second].dataset.userHeight = "1";
  }
}
function clearWordHighlight(): void {
  if (typeof CSS !== "undefined" && "highlights" in CSS) {
    (CSS as unknown as { highlights: { delete: (name: string) => void } }).highlights.delete("word-highlight");
  }
}
function highlightWord(word: string): void {
  if (!editor || !word || word.length > 64 || typeof Highlight === "undefined" || typeof CSS === "undefined" || !("highlights" in CSS)) return;
  clearWordHighlight();
  const highlight = new Highlight();
  const walker = document.createTreeWalker(editor, NodeFilter.SHOW_TEXT);
  let node: Text | null;
  while ((node = walker.nextNode() as Text | null)) {
    for (const index of findWordOccurrences(node.data, word)) {
      const range = document.createRange();
      range.setStart(node, index);
      range.setEnd(node, index + word.length);
      highlight.add(range);
    }
  }
  if (highlight.size > 0) {
    (CSS as unknown as { highlights: { set: (name: string, highlight: Highlight) => void } }).highlights.set("word-highlight", highlight);
  }
}
function activeTableCell(): HTMLTableCellElement | null {
  const selection = window.getSelection();
  if (!editor || !selection?.rangeCount) return null;
  const start = selection.getRangeAt(0).startContainer;
  const element = start instanceof Element ? start : start.parentElement;
  const cell = element?.closest("td,th");
  return cell instanceof HTMLTableCellElement && editor.contains(cell) ? cell : null;
}
function activeTable(): HTMLTableElement | null {
  const cell = activeTableCell();
  if (cell) return cell.closest("table");
  const selection = window.getSelection();
  if (!editor || !selection?.rangeCount) return null;
  const start = selection.getRangeAt(0).startContainer;
  const element = start instanceof Element ? start : start.parentElement;
  const table = element?.closest("table");
  return table instanceof HTMLTableElement && editor.contains(table) ? table : null;
}
function activeCellPosition(table: HTMLTableElement): { row: HTMLTableRowElement | null; rowIndex: number; columnIndex: number } {
  const cell = activeTableCell();
  const row = cell?.closest("tr") ?? null;
  const rows = Array.from(table.rows);
  const rowIndex = row ? rows.findIndex((candidate) => candidate === row) : -1;
  const columnIndex = row && cell ? Array.from(row.cells).indexOf(cell) : -1;
  return { row, rowIndex, columnIndex };
}
function tableColumnCount(table: HTMLTableElement): number {
  return Array.from(table.rows).reduce((count, row) => Math.max(count, row.cells.length), 1);
}
function focusTableCell(cell: HTMLTableCellElement | null): void {
  if (!cell || !editor?.contains(cell)) return;
  const range = document.createRange();
  range.selectNodeContents(cell);
  range.collapse(false);
  const selection = window.getSelection();
  selection?.removeAllRanges();
  selection?.addRange(range);
  rememberEditorSelection();
}
function insertTable(rows: number, columns: number): void {
  if (!editor) return;
  const rowCount = Math.max(1, Math.min(20, Math.trunc(rows) || 1));
  const columnCount = Math.max(1, Math.min(10, Math.trunc(columns) || 1));
  const table = createTable(Array.from({ length: rowCount }, () => Array.from({ length: columnCount }, () => "")));
  const block = rememberedEditorBlock();
  if (block) block.before(table);
  else editor.append(table);
  refresh();
  focusTableCell(table.rows[0]?.cells[0] ?? null);
  syncTableControls();
}
function insertMarkdownTable(text: string): void {
  if (!editor) return;
  const rows = parseMarkdownTable(text);
  if (!rows) return setStatus("未找到 Markdown 表格，请粘贴以“|”分隔的表格文本");
  const table = createTable(rows);
  const block = rememberedEditorBlock();
  if (block) block.before(table);
  else editor.append(table);
  refresh();
  focusTableCell(table.rows[0]?.cells[0] ?? null);
  syncTableControls();
  setStatus(`已插入 ${rows.length} 行 Markdown 表格`);
}
function addTableRow(table: HTMLTableElement, position: "above" | "below"): void {
  const { rowIndex, columnIndex } = activeCellPosition(table);
  const reference = rowIndex >= 0 ? table.rows[rowIndex] : null;
  const columnCount = tableColumnCount(table);
  const row = document.createElement("tr");
  for (let index = 0; index < columnCount; index += 1) row.append(document.createElement("td"));
  if (reference && position === "above") reference.before(row);
  else if (reference) reference.after(row);
  else if (position === "above") table.tBodies[0]?.prepend(row);
  else table.tBodies[0]?.append(row);
  refresh();
  focusTableCell(row.cells[Math.max(0, Math.min(columnCount - 1, Math.max(0, columnIndex)))] ?? null);
}
function removeTableRow(table: HTMLTableElement): void {
  const { row, rowIndex, columnIndex } = activeCellPosition(table);
  if (!row || rowIndex < 0) return;
  if (table.rows.length <= 1) {
    row.querySelectorAll("td,th").forEach((cell) => { cell.textContent = ""; });
    refresh();
    focusTableCell(row.cells[0] ?? null);
    return;
  }
  row.remove();
  refresh();
  const targetRow = table.rows[Math.min(rowIndex, table.rows.length - 1)];
  focusTableCell(targetRow?.cells[Math.max(0, columnIndex)] ?? targetRow?.cells[0] ?? null);
}
function addTableColumn(table: HTMLTableElement, position: "left" | "right"): void {
  const { rowIndex, columnIndex } = activeCellPosition(table);
  Array.from(table.rows).forEach((row) => {
    const insertBefore = columnIndex >= 0 ? row.cells[columnIndex] ?? null : null;
    const cell = document.createElement("td");
    if (insertBefore && position === "left") insertBefore.before(cell);
    else if (insertBefore) insertBefore.after(cell);
    else row.append(cell);
  });
  refresh();
  const targetRow = table.rows[Math.max(0, rowIndex)] ?? table.rows[0];
  const targetColumn = Math.min(tableColumnCount(table) - 1, Math.max(0, columnIndex) + (position === "right" ? 1 : 0));
  focusTableCell(targetRow?.cells[targetColumn] ?? null);
}
function removeTableColumn(table: HTMLTableElement): void {
  const { rowIndex, columnIndex } = activeCellPosition(table);
  if (columnIndex < 0) return;
  if (tableColumnCount(table) <= 1) {
    Array.from(table.rows).forEach((row) => { if (row.cells[0]) row.cells[0].textContent = ""; });
    refresh();
    focusTableCell(table.rows[Math.min(Math.max(0, rowIndex), table.rows.length - 1)]?.cells[0] ?? null);
    return;
  }
  Array.from(table.rows).forEach((row) => row.cells[columnIndex]?.remove());
  refresh();
  const targetRow = table.rows[Math.min(Math.max(0, rowIndex), table.rows.length - 1)];
  focusTableCell(targetRow?.cells[Math.min(tableColumnCount(table) - 1, columnIndex)] ?? null);
}
function deleteTable(table: HTMLTableElement): void {
  const next = table.nextElementSibling instanceof HTMLElement ? table.nextElementSibling : table.previousElementSibling;
  table.remove();
  refresh();
  if (next instanceof HTMLTableElement) focusTableCell(next.rows[0]?.cells[0] ?? null);
  else if (next) {
    const range = document.createRange();
    range.selectNodeContents(next);
    range.collapse(false);
    const selection = window.getSelection();
    selection?.removeAllRanges();
    selection?.addRange(range);
  }
  syncTableControls();
}
function syncTableControls(): void {
  const table = activeTable();
  [tableRowAbove, tableRowBelow, tableColumnLeft, tableColumnRight, tableRowRemove, tableColumnRemove, tableDelete].forEach((button) => {
    if (!button) return;
    button.disabled = !table;
    if (table) button.title = "";
    else button.title = "请先点击表格内的单元格";
  });
}

// ---- 代码块功能 ----
function detectIndent(text: string): number {
  const match = text.match(/^(\s*)/);
  return match ? match[1].length : 0;
}

type CodeFoldState = { roots: Set<number> };

function initFoldState(): CodeFoldState { return { roots: new Set() }; }

// 文本变更后重建行号旁列（只操作旁列，不重建文本区，因此撤销栈不受影响）
function syncCodeEditorHeight(editorEl: HTMLTextAreaElement): void {
  // field-sizing: content 的 JS 后备：内容变多时撑高自身，避免显示不全
  editorEl.style.height = "auto";
  const next = Math.max(62, editorEl.scrollHeight);
  editorEl.style.height = `${next}px`;
}

// 文本变更后重建行号旁列（只操作旁列，不重建文本区，因此撤销栈不受影响）
function rebuildCodeGutter(content: HTMLElement, editorEl: HTMLTextAreaElement, fold: CodeFoldState): void {
  if (!content || !editorEl) return;
  const text = editorEl.value;
  const lines = text.split("\n");
  let gutter = content.querySelector<HTMLElement>(".code-gutter");
  if (!gutter) { gutter = document.createElement("div"); gutter.className = "code-gutter"; content.prepend(gutter); }
  gutter.replaceChildren();
  // 预计算每行之后是否存在缩进更深的行，决定它能否作为折叠根
  const hasDeeperAfter = new Array<boolean>(lines.length).fill(false);
  let maxDeeperSeen = 0;
  for (let k = lines.length - 1; k >= 0; k--) {
    const indent = detectIndent(lines[k]);
    hasDeeperAfter[k] = indent < maxDeeperSeen;
    if (indent > maxDeeperSeen) maxDeeperSeen = indent;
  }
  const activeStack: number[] = []; // 尚未结束的折叠根行号
  lines.forEach((line, idx) => {
    const indent = detectIndent(line);
    // 任何缩进不大于当前行的折叠根都不再覆盖当前行
    while (activeStack.length && detectIndent(lines[activeStack[activeStack.length - 1]]) >= indent) activeStack.pop();
    const inFolded = activeStack.length > 0;
    const isRoot = fold.roots.has(idx) && !inFolded;
    if (isRoot) activeStack.push(idx);
    const num = document.createElement("div");
    num.className = "code-gutter-line";
    num.textContent = String(idx + 1);
    num.setAttribute("contenteditable", "false");
    num.setAttribute("aria-hidden", "true");
    if (isRoot) num.classList.add("fold-root");
    num.addEventListener("click", (e) => {
      e.stopPropagation();
      if (isRoot) {
        fold.roots.delete(idx);
      } else if (!inFolded && hasDeeperAfter[idx]) {
        fold.roots.add(idx);
      } else if (inFolded) {
        // 点击已折叠区域内的行号：展开到这一行为止
        const toClear: number[] = [];
        fold.roots.forEach((root) => { if (root <= idx) toClear.push(root); });
        toClear.forEach((root) => fold.roots.delete(root));
      }
      rebuildCodeGutter(content, editorEl, fold);
    });
    gutter.append(num);
  });
  applyCodeReadonly(content, fold);
  syncCodeEditorHeight(editorEl);
}
function applyCodeReadonly(content: HTMLElement, fold: CodeFoldState): void {
  const editorEl = content.querySelector<HTMLTextAreaElement>(".code-editor");
  if (!editorEl) return;
  editorEl.readOnly = fold.roots.size > 0;
}
function createCodeBlock(text: string): HTMLDivElement {
  const block = document.createElement("div");
  block.className = "code-block";
  // 外壳（标题栏、行号列）整体不可编辑，只有内部 textarea 可输入；
  // 这样行号列不会被用户直接编辑，行为接近 VSCode。
  // 标题栏
  const header = document.createElement("div");
  header.className = "code-block-header";
  const foldBtn = document.createElement("span");
  foldBtn.className = "code-fold-btn";
  foldBtn.textContent = "▾"; // 代码块默认展开，箭头指向收起
  const langLabel = document.createElement("span");
  const deleteBtn = document.createElement("button");
  deleteBtn.type = "button";
  deleteBtn.className = "code-delete-btn";
  deleteBtn.textContent = "删除";
  deleteBtn.title = "删除代码块";
  langLabel.className = "code-lang-label";
  langLabel.textContent = "code";
  header.append(foldBtn, langLabel, deleteBtn);
  // 内容区：文本编辑区 + 行号旁列（VSCode 式：行号列与文本区同步滚动）
  const content = document.createElement("div");
  content.className = "code-body";
  const gutter = document.createElement("div");
  gutter.className = "code-gutter";
  gutter.setAttribute("contenteditable", "false");
  gutter.setAttribute("aria-hidden", "true");
  const editorEl = document.createElement("textarea");
  editorEl.className = "code-editor";
  editorEl.spellcheck = false;
  editorEl.value = text.replace(/\r\n?/g, "\n");
  content.append(gutter, editorEl);
  const fold = initFoldState();
  // 输入时仅重绘旁列并同步高度，不重建文本区
  editorEl.addEventListener("input", () => {
    rebuildCodeGutter(content, editorEl, fold);
  });
  // 文本区滚动时行号列跟随（VSCode 行为）
  editorEl.addEventListener("scroll", () => {
    gutter.scrollTop = editorEl.scrollTop;
  });
  editorEl.addEventListener("keydown", (ke) => {
    if (ke.key === "Tab" && !ke.shiftKey) {
      ke.preventDefault();
      const start = editorEl.selectionStart;
      const end = editorEl.selectionEnd;
      editorEl.setRangeText("    ", start, end, "end");
      editorEl.dispatchEvent(new Event("input", { bubbles: true }));
      return;
    }
    const emptyCode = !editorEl.value.trim();
    if ((ke.key === "Backspace" || ke.key === "Delete") && emptyCode) {
      // 空代码块退格：删除整个代码块
      ke.preventDefault();
      block.remove();
      refresh();
    }
  });
  deleteBtn.addEventListener("click", (e) => {
    e.stopPropagation();
    block.remove();
    refresh();
  });
  // 标题栏点击：整体折叠/展开
  header.addEventListener("click", () => {
    content.classList.toggle("collapsed");
    foldBtn.textContent = content.classList.contains("collapsed") ? "▸" : "▾";
  });
  block.append(header, content);
  rebuildCodeGutter(content, editorEl, fold);
  return block;
}
function convertToCodeBlock(): void {
  if (!editor) return;
  const selection = window.getSelection();
  const range = selection?.rangeCount ? selection.getRangeAt(0) : null;
  if (!range || range.collapsed) {
    // 无选中内容，处理当前 block
    const block = currentEditorBlock();
    if (!block || block.classList.contains("code-block")) return;
    const tag = block.tagName.toLowerCase();
    if (tag !== "p") return;
    const text = block.textContent ?? "";
    if (!text.trim()) return;
    const blockEl = createCodeBlock(text);
    const range2 = document.createRange();
    range2.selectNodeContents(block);
    range2.collapse(false);
    const sel2 = window.getSelection();
    sel2?.removeAllRanges();
    sel2?.addRange(range2);
    document.execCommand("insertHTML", false, blockEl.outerHTML);
    block.remove();
    refresh();
    return;
  }
  // 有选中内容，收集所有相交的 p 段落
  const blocks: HTMLElement[] = [];
  for (const child of editor.children) {
    const el = child as HTMLElement;
    if (el.tagName.toLowerCase() === "p" && range.intersectsNode(el)) {
      blocks.push(el);
    }
  }
  if (!blocks.length) return;
  const texts = blocks.map(b => b.textContent ?? "");
  const blockEl = createCodeBlock(texts.join("\n"));
  const range2 = document.createRange();
  const anchorNode = blocks[blocks.length - 1];
  range2.setStartAfter(anchorNode);
  range2.setEndAfter(anchorNode);
  const sel2 = window.getSelection();
  sel2?.removeAllRanges();
  sel2?.addRange(range2);
  document.execCommand("insertHTML", false, blockEl.outerHTML);
  blocks.forEach((b) => b.remove());
  refresh();
}
function refresh(): void { normalizeHeadingPresentation(); updateWordCount(); applyBodyFolding(); syncBodyFoldToggle(); refreshNavigation(); scheduleSave(); }
function refreshAfterEditorInput(): void {
  const block = currentEditorBlock();
  normalizeHeadingPresentation();
  updateWordCount();
  applyBodyFolding();
  // Normal body typing must not rebuild either navigation panel. Rebuild only
  // when the edited block is a heading, so heading text still stays in sync.
  if (block && headingLevel(block) > 0) refreshNavigation();
  scheduleSave();
}
async function openDocx(path?: string): Promise<void> {
  const bridge = nativeBridge();
  if (!bridge || !editor) return setStatus("桌面桥接不可用");
  if (saveInProgress || fileOperationInProgress) return;
  fileOperationInProgress = true;
  try {
    const response = await (path ? bridge.openDocxAtPath(path) : bridge.openDocx());
    if (!response) return;
    const parsed = JSON.parse(response) as { blocks?: EditorBlock[]; page?: PageSize; path?: string; activated?: boolean };
    if (parsed.activated) return setStatus("已切换到该文件的现有窗口");
    if (!parsed.blocks?.length) throw new Error("文档没有可编辑区块");
    // Remember how the previously open document was being read before its
    // content is replaced.
    saveViewState();
    const elements = parsed.blocks.map((block) => {
      if (block.kind === "table") return createTable(block.rows, block.widths, block.heights, block.rowRuns);
      if (block.kind === "list") return createList(block.ordered, block.items, block.itemRuns);
      if (block.kind === "code") return createCodeBlock(block.text);
      const element = document.createElement(block.kind === "heading" ? `h${Math.min(6, Math.max(1, block.level))}` : "p");
      appendRuns(element, normalizeImportedText(block.text), block.runs);
      return element;
    });
    editor.replaceChildren(...elements);
    clearWordHighlight();
    page = parsed.page ?? page;
    documentPath = parsed.path ?? null;
    activePrimary = null;
    activeHeading = null;
    allBodyCollapsed = false;
    editor.scrollTop = 0;
    applyPage();
    refresh();
    restoreDocumentViewState();
    resetDocumentSaveState();
    setStatus("已打开");
  } catch (error) {
    setStatus(`打开失败：${error instanceof Error ? error.message : "未知错误"}`);
  } finally {
    fileOperationInProgress = false;
  }
}
async function saveDocx(): Promise<void> {
  const bridge = nativeBridge();
  if (!bridge) return setStatus("桌面桥接不可用");
  if (saveInProgress || fileOperationInProgress) return;
  saveInProgress = true;
  // Capture before awaiting the native writer; later edits are still unsaved.
  const submittedSnapshot = documentSnapshot();
  setDocumentState("saving");
  try {
    setStatus("正在保存…");
    const response = await bridge.saveDocx(submittedSnapshot, documentPath ?? "");
    if (!response) { setDocumentState(documentSaveState.isDirty ? "dirty" : "saved"); return setStatus("已取消保存"); }
    const parsed = JSON.parse(response) as { saved?: string; activated?: boolean };
    if (parsed.activated) { setDocumentState(documentSaveState.isDirty ? "dirty" : "saved"); return setStatus("该文件已在其他窗口打开，未覆盖保存"); }
    if (!parsed.saved) throw new Error("未收到保存成功确认");
    documentPath = parsed.saved;
    documentSaveState.markSaved(submittedSnapshot);
    documentSaveState.update(documentSnapshot());
    setDocumentWindowTitle();
    setDocumentState(documentSaveState.isDirty ? "dirty" : "saved");
    setStatus(documentSaveState.isDirty ? "已保存，仍有新的修改未保存" : "已保存");
  } catch (error) {
    setDocumentState(documentSaveState.isDirty ? "dirty" : "saved");
    setStatus(`保存失败：${error instanceof Error ? error.message : "未知错误"}`);
  } finally {
    saveInProgress = false;
  }
}
async function openDocxInNewWindow(): Promise<void> {
  const bridge = nativeBridge();
  if (!bridge) return setStatus("桌面桥接不可用");
  if (saveInProgress || fileOperationInProgress) return;
  fileOperationInProgress = true;
  try {
    const response = await bridge.openDocxInNewWindow();
    if (!response) return;
    const parsed = JSON.parse(response) as { activated?: boolean };
    setStatus(parsed.activated ? "已切换到该文件的现有窗口" : "已在新窗口打开");
  } catch (error) {
    setStatus(`新窗口打开失败：${error instanceof Error ? error.message : "未知错误"}`);
  } finally {
    fileOperationInProgress = false;
  }
}
async function openInitialDocx(): Promise<void> { const path = await nativeBridge()?.initialDocumentPath(); if (path) await openDocx(path); }
function showResourceStats(data: { systemCpuPercent: number; systemMemoryUsedBytes: number; systemMemoryTotalBytes: number }): void { if (monitorState) monitorState.textContent = `CPU ${data.systemCpuPercent.toFixed(0)}% · 内存 ${(data.systemMemoryUsedBytes / data.systemMemoryTotalBytes * 100).toFixed(0)}%`; }
async function refreshResources(): Promise<void> { if (receivedResourceHeartbeat) return; const bridge = nativeBridge(); if (!monitorState) return; if (!bridge) { monitorState.textContent = "资源监控：连接中"; return; } try { showResourceStats(JSON.parse(await bridge.runtimeStats()) as { systemCpuPercent: number; systemMemoryUsedBytes: number; systemMemoryTotalBytes: number }); } catch { monitorState.textContent = "资源监控：正在连接"; } }

document.querySelector("#open-docx-button")?.addEventListener("click", () => void openDocx()); document.querySelector("#open-docx-new-window-button")?.addEventListener("click", () => void openDocxInNewWindow()); document.querySelector("#save-docx-button")?.addEventListener("click", () => void saveDocx());
tableToggle?.addEventListener("click", () => { if (!tablePanel) return; const open = tablePanel.hidden; tablePanel.hidden = !open; tableToggle.setAttribute("aria-expanded", String(open)); if (open) tableRowsInput?.focus(); });
tableInsert?.addEventListener("click", () => insertTable(Number(tableRowsInput?.value), Number(tableColumnsInput?.value)));
tableRowAbove?.addEventListener("click", () => { const table = activeTable(); if (table) addTableRow(table, "above"); });
tableRowBelow?.addEventListener("click", () => { const table = activeTable(); if (table) addTableRow(table, "below"); });
tableColumnLeft?.addEventListener("click", () => { const table = activeTable(); if (table) addTableColumn(table, "left"); });
tableColumnRight?.addEventListener("click", () => { const table = activeTable(); if (table) addTableColumn(table, "right"); });
tableRowRemove?.addEventListener("click", () => { const table = activeTable(); if (table) removeTableRow(table); });
tableColumnRemove?.addEventListener("click", () => { const table = activeTable(); if (table) removeTableColumn(table); });
tableDelete?.addEventListener("click", () => { const table = activeTable(); if (table) deleteTable(table); });
tableMarkdownInsert?.addEventListener("click", () => insertMarkdownTable(tableMarkdown?.value ?? ""));
findReplaceToggle?.addEventListener("click", () => { if (!findReplacePanel) return; const open = findReplacePanel.hidden; findReplacePanel.hidden = !open; findReplaceToggle.setAttribute("aria-expanded", String(open)); if (open) findText?.focus(); });
document.querySelector("#find-previous")?.addEventListener("click", () => findMatch(true));
document.querySelector("#find-next")?.addEventListener("click", () => findMatch());
document.querySelector("#replace-current")?.addEventListener("click", replaceCurrentMatch);
document.querySelector("#replace-all")?.addEventListener("click", replaceAllMatches);
findText?.addEventListener("keydown", (event) => { if (event.key === "Enter") { event.preventDefault(); findMatch(event.shiftKey); } });
styleSelector?.addEventListener("pointerdown", rememberEditorSelection);
styleSelector?.addEventListener("change", setStyle);
// 面板按钮抢走焦点会丢选区，按下时既阻止默认行为又记住当前位置。
colorToggle?.addEventListener("pointerdown", (event) => { event.preventDefault(); rememberEditorSelection(); });
colorPanel?.addEventListener("pointerdown", (event) => { event.preventDefault(); rememberEditorSelection(); });
colorToggle?.addEventListener("click", () => {
  if (!colorPanel) return;
  const open = colorPanel.hidden;
  colorPanel.hidden = !open;
  colorToggle.setAttribute("aria-expanded", String(open));
  if (open) renderColorPalette();
});
document.addEventListener("pointerdown", (event) => {
  if (!colorPanel || colorPanel.hidden) return;
  const target = event.target;
  if (target instanceof Node && (colorPanel.contains(target) || colorToggle?.contains(target))) return;
  closeColorPanel();
}, true);
editor?.addEventListener("keydown", (event) => {
  if (event.key !== "Enter" || event.shiftKey || event.isComposing) return;
  const headingBeforeEnter = currentEditorBlock();
  if (!headingBeforeEnter || !headingLevel(headingBeforeEnter)) return;

  // Let Chromium split the heading first, then turn the newly-created block
  // into a real paragraph.  Doing this before Enter would also demote the
  // heading the user has just finished.
  window.requestAnimationFrame(() => {
    const newBlock = currentEditorBlock();
    if (!newBlock || newBlock === headingBeforeEnter || !editor?.contains(newBlock)) return;
    const paragraph = document.createElement("p");
    paragraph.append(...newBlock.childNodes);
    newBlock.replaceWith(paragraph);
    const selection = window.getSelection();
    const range = document.createRange();
    range.selectNodeContents(paragraph);
    range.collapse(true);
    selection?.removeAllRanges();
    selection?.addRange(range);
    rememberEditorSelection();
    syncStyleSelectorToCursor();
    refresh();
  });
});
editor?.addEventListener("input", () => { rememberEditorSelection(); syncStyleSelectorToCursor(); refreshAfterEditorInput(); });
// 外部粘贴默认降为纯文本，避免把网页/其他编辑器里的 span 行内样式带进正文；
// 但 GFM 管道表格是例外，直接渲染成表格。代码块内部是真正的 textarea，
// 保留其原生粘贴行为。
editor?.addEventListener("paste", (event) => {
  if (event.target instanceof HTMLTextAreaElement) return;
  const clipboard = event.clipboardData;
  if (!clipboard) return;
  event.preventDefault();
  const text = clipboard.getData("text/plain").replace(/\r\n?/g, "\n");
  if (!text) return;
  if (looksLikeMarkdownTable(text)) insertMarkdownTable(text);
  else document.execCommand("insertText", false, text);
});
editor?.addEventListener("keyup", () => { rememberEditorSelection(); syncStyleSelectorToCursor(); });
editor?.addEventListener("mouseup", (event) => {
  const fallbackBlock = event.target instanceof Node ? editorBlockForNode(event.target) : null;
  window.requestAnimationFrame(() => {
    const selection = window.getSelection();
    // Chromium occasionally leaves Selection on the previous heading after a
    // click into the immediately following paragraph.  For a simple click,
    // anchor it at the actual pointer position before reading its block.
    if (selection?.isCollapsed) {
      const range = document.caretRangeFromPoint?.(event.clientX, event.clientY);
      if (range && editor?.contains(range.startContainer)) {
        selection.removeAllRanges();
        selection.addRange(range);
      }
    }
    rememberEditorSelection();
    syncStyleSelectorToCursor(fallbackBlock);
  });
});
editor?.addEventListener("focus", () => { rememberEditorSelection(); syncStyleSelectorToCursor(); });
editor?.addEventListener("dblclick", () => {
  const selection = window.getSelection();
  const word = selection?.toString().trim() ?? "";
  if (word) highlightWord(word);
});
document.addEventListener("selectionchange", () => { rememberEditorSelection(); syncTableControls(); if (!applyingStyle) syncStyleSelectorToCursor(); });
[[primaryMin,"min"],[primaryMax,"max"],[secondaryMin,"secondaryMin"],[secondaryMax,"secondaryMax"]].forEach(([select, role]) => (select as HTMLSelectElement | null)?.addEventListener("change", () => { const value = Number((select as HTMLSelectElement).value); if (role === "min") primaryRange.min = value; if (role === "max") primaryRange.max = value; if (role === "secondaryMin") secondaryRange.min = value; if (role === "secondaryMax") secondaryRange.max = value; syncRangeControls(); refreshNavigation(); }));
navigationScopeToggle?.addEventListener("click", () => { scopeNavigationToActiveHeading = !scopeNavigationToActiveHeading; syncRangeControls(); refreshNavigation(); });
pagePreset?.addEventListener("change", () => { if (pagePreset.value === "custom") { pageFields!.hidden = false; return; } const [widthMm, heightMm] = pagePreset.value.split("x").map(Number); setPage({ widthMm, heightMm }); });
[pageWidth, pageHeight].forEach((input) => input?.addEventListener("change", () => setPage({ widthMm: Number(pageWidth?.value), heightMm: Number(pageHeight?.value) })));
bodyFoldToggle?.addEventListener("click", () => { if (allBodyCollapsed) { allBodyCollapsed = false; globallyExpandedSections.clear(); editor?.querySelectorAll(".section-collapsed").forEach((heading) => heading.classList.remove("section-collapsed")); } else { allBodyCollapsed = true; globallyExpandedSections.clear(); } applyBodyFolding(); syncBodyFoldToggle(); scheduleSave(); saveViewState(); });
navigationToggle?.addEventListener("click", () => { navigationCollapsed = !navigationCollapsed; syncNavigationToggle(); scheduleSave(); });
navDivider?.addEventListener("pointerdown", (event) => {
  if (event.button !== 0) return;
  event.preventDefault();
  navDragging = true;
  navDivider.classList.add("is-dragging");
  document.body.style.cursor = "row-resize";
  navDivider.setPointerCapture(event.pointerId);
  navSplitFromPointer(event.clientY);
});
navDivider?.addEventListener("pointermove", (event) => {
  if (!navDragging) return;
  navSplitFromPointer(event.clientY);
});
const endNavDrag = (): void => {
  if (!navDragging) return;
  navDragging = false;
  navDivider?.classList.remove("is-dragging");
  document.body.style.cursor = "";
  scheduleSave();
};
navDivider?.addEventListener("pointerup", endNavDrag);
navDivider?.addEventListener("pointercancel", endNavDrag);
navDivider?.addEventListener("keydown", (event) => {
  let next: number | null = null;
  if (event.key === "ArrowUp") next = navSplit - .05;
  else if (event.key === "ArrowDown") next = navSplit + .05;
  else if (event.key === "Home") next = .15;
  else if (event.key === "End") next = .85;
  if (next === null) return;
  event.preventDefault();
  navSplit = Math.min(.85, Math.max(.15, next));
  applyNavSplit();
  scheduleSave();
});
document.querySelector("#resource-clean")?.addEventListener("click", async () => { const bridge = nativeBridge(); if (!bridge || !monitorState) return; monitorState.textContent = "正在清理应用与系统工作集…"; try { const result = JSON.parse(await bridge.cleanupGlobalResources()) as { applicationCleanedCount?: number; systemCleanedCount?: number; cleanedCount?: number }; const systemCount = result.systemCleanedCount ?? result.cleanedCount ?? 0; monitorState.textContent = `已清理：应用 ${result.applicationCleanedCount ?? 0} · 系统 ${systemCount} 个工作集`; } catch { monitorState.textContent = "资源清理失败"; } });
document.addEventListener("mousemove", (event) => {
  if (tableResize) { applyTableResize(event); return; }
  if (!editorStage) return;
  const hit = tableResizeHit(event);
  editorStage.style.cursor = hit ? (hit.mode === "column" ? "col-resize" : "row-resize") : "";
});
document.addEventListener("mousedown", (event) => {
  if (event.button !== 0) return;
  const hit = tableResizeHit(event);
  if (!hit) return;
  event.preventDefault();
  // Lock in the current sizes for every column/row first, so fixed table
  // layout has explicit widths/heights to hold and only the dragged border
  // pair changes while dragging.
  if (hit.mode === "column") {
    const widths = Array.from(hit.table.rows[0]?.cells ?? [], (cell) => cell.getBoundingClientRect().width);
    Array.from(hit.table.rows).forEach((row) => {
      Array.from(row.cells).forEach((cell, columnIndex) => {
        cell.style.width = `${Math.round(widths[columnIndex] ?? cell.getBoundingClientRect().width)}px`;
      });
    });
    tableResize = { mode: "column", table: hit.table, index: hit.index, edge: hit.edge, startX: event.clientX, startY: event.clientY, sizes: widths };
    return;
  }
  const heights = Array.from(hit.table.rows, (row) => row.getBoundingClientRect().height);
  tableResize = {
    mode: "row",
    table: hit.table,
    index: hit.index,
    edge: hit.edge,
    startX: event.clientX,
    startY: event.clientY,
    sizes: heights,
  };
});
document.addEventListener("mouseup", () => {
  if (!tableResize) return;
  tableResize = null;
  refresh();
});
window.addEventListener("resize", () => fitTablesToBody());
editorStage?.addEventListener("scroll", () => scheduleViewStateSave(), { passive: true });
window.addEventListener("pagehide", saveViewState);
window.addEventListener("beforeunload", saveViewState);
editorStage?.addEventListener("wheel", (event) => { if (!event.ctrlKey) return; event.preventDefault(); documentZoom = Math.max(.6, Math.min(1.8, Math.round((documentZoom + (event.deltaY < 0 ? .1 : -.1)) * 10) / 10)); applyPage(); scheduleSave(); }, { passive: false });
editorStage?.addEventListener("pointerdown", (event) => {
  const target = event.target instanceof Element ? event.target.closest("h1,h2,h3,h4,h5,h6") as HTMLElement | null : null;
  if (target && event.clientX - target.getBoundingClientRect().left <= 24) {
    event.preventDefault();
    const topLevel = topLevelHeadingFor(target);
    if (allBodyCollapsed && topLevel) {
      if (target === topLevel && globallyExpandedSections.has(topLevel)) globallyExpandedSections.delete(topLevel);
      else if (!globallyExpandedSections.has(topLevel)) globallyExpandedSections.add(topLevel);
      else target.classList.toggle("section-collapsed");
      applyBodyFolding();
      scheduleSave();
      scheduleViewStateSave();
      return;
    }
    target.classList.toggle("section-collapsed");
    applyBodyFolding();
    scheduleSave();
    scheduleViewStateSave();
    return;
  }
  clearNavigationTarget();
});
const webviewEvents = (window as Window & { chrome?: { webview?: { addEventListener?: (type: string, listener: (event: MessageEvent<{ type?: string; data?: { systemCpuPercent: number; systemMemoryUsedBytes: number; systemMemoryTotalBytes: number } }>) => void) => void } } }).chrome?.webview;
webviewEvents?.addEventListener?.("message", (event) => { if (event.data?.type !== "runtime-stats" || !event.data.data) return; receivedResourceHeartbeat = true; showResourceStats(event.data.data); });
document.addEventListener("keydown", (event) => {
  if (!event.ctrlKey) return;
  if (event.key.toLowerCase() === "s") { event.preventDefault(); void saveDocx(); }
  if (event.key.toLowerCase() === "c" && event.shiftKey) {
    event.preventDefault();
    convertToCodeBlock();
    return;
  }
  if (event.key === "ArrowUp" || event.key === "ArrowDown") {
    const selection = window.getSelection();
    const range = selection?.rangeCount ? selection.getRangeAt(0) : null;
    const headings = range && editor ? [...editor.children].filter((child): child is HTMLElement => headingLevel(child) > 0 && range.intersectsNode(child)) : [];
    if (!headings.length) return;
    event.preventDefault();
    headings.forEach((heading) => {
      const next = Math.max(1, Math.min(6, headingLevel(heading) + (event.key === "ArrowUp" ? -1 : 1)));
      if (next === headingLevel(heading)) return;
      const replacement = document.createElement(`h${next}`);
      replacement.append(...heading.childNodes);
      heading.replaceWith(replacement);
    });
    refresh();
  }
});

renderStyleSelector(); syncRangeControls(); restoreDraft(); applyNavSplit(); syncNavigationToggle(); applyPage(); resetDocumentSaveState(); refresh(); syncTableControls(); colorUsage = parseColorUsage(localStorage.getItem(colorUsageKey)); renderColorPalette(); void openInitialDocx(); void refreshResources(); window.setInterval(() => void refreshResources(), 10000);
