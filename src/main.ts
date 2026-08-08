import "./styles.css";

type TextBlock = { kind: "heading" | "paragraph"; level: number; text: string };
type TableBlock = { kind: "table"; rows: string[][] };
type ListBlock = { kind: "list"; ordered: boolean; items: string[] };
type EditorBlock = TextBlock | TableBlock | ListBlock;
type PageSize = { widthMm: number; heightMm: number };
type NativeBridge = { openDocx: () => Promise<string>; openDocxAtPath: (path: string) => Promise<string>; openDocxInNewWindow: () => Promise<string>; initialDocumentPath: () => Promise<string>; setWindowTitle: (path: string) => Promise<void>; saveDocx: (payload: string, destinationPath: string) => Promise<string>; runtimeStats: () => Promise<string>; cleanupGlobalResources: () => Promise<string> };
type OutlineItem = { heading: HTMLElement; level: number; index: number; text: string };

const draftKey = "light-docx-draft-v3";
const editor = document.querySelector<HTMLElement>("#editor");
const outline = document.querySelector<HTMLElement>("#outline");
const secondaryOutline = document.querySelector<HTMLElement>("#secondary-outline");
const outlineCount = document.querySelector<HTMLElement>("#outline-count");
const wordCount = document.querySelector<HTMLElement>("#word-count");
const documentStatus = document.querySelector<HTMLElement>("#document-status");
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

let primaryRange = { min: 1, max: 3 };
let secondaryRange = { min: 4, max: 6 };
let scopeNavigationToActiveHeading = false;
let activePrimary: HTMLElement | null = null;
let activeHeading: HTMLElement | null = null;
let page: PageSize = { widthMm: 210, heightMm: 297 };
let allBodyCollapsed = false;
const globallyExpandedSections = new Set<HTMLElement>();
let saveTimer: number | undefined;
let documentZoom = 1;
let documentPath: string | null = null;
let receivedResourceHeartbeat = false;
let lastEditorSelection: Range | null = null;
let applyingStyle = false;
let draggedOutlineItem: OutlineItem | null = null;
let activeFindRange: Range | null = null;
let navigationCollapsed = false;

// Word documents in the wild often use a pair of non-breaking spaces as a
// visual line separator.  Keep a single NBSP as an ordinary space, but turn a
// separator pair (including the normal spaces between it) into a real line
// break before the content reaches the browser.
function normalizeImportedText(text: string): string {
  return text.replace(/\u00a0(?:[ \t]*\u00a0)+/g, "\n").replace(/\u00a0/g, " ");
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
function setDocumentWindowTitle(path: string | null): void {
  if (!path) return;
  document.title = path;
  void nativeBridge()?.setWindowTitle(path);
}
function draftStatus(): void { setStatus("草稿已保存"); }
function headingLevel(element: Element): number { return /^H[1-6]$/.test(element.tagName) ? Number(element.tagName.slice(1)) : 0; }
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
function documentBlocks(): EditorBlock[] {
  if (!editor) return [];
  return [...editor.children].flatMap((node): EditorBlock[] => {
    const tag = node.tagName.toLowerCase();
    if (tag === "table") return [{ kind: "table", rows: [...node.querySelectorAll("tr")].map((row) => [...row.querySelectorAll("th,td")].map((cell) => cell.textContent ?? "")) }];
    if (tag === "ul" || tag === "ol") return [{ kind: "list", ordered: tag === "ol", items: [...node.querySelectorAll(":scope > li")].map((item) => item.textContent ?? "") }];
    if (/^h[1-6]$/.test(tag)) return [{ kind: "heading", level: Number(tag.slice(1)), text: node.textContent ?? "" }];
    return [{ kind: "paragraph", level: 0, text: node.textContent ?? "" }];
  });
}
function persistDraft(): void { if (!editor) return; localStorage.setItem(draftKey, JSON.stringify({ html: editor.innerHTML, page, documentZoom, documentPath, navigationCollapsed })); draftStatus(); }
function scheduleSave(): void { window.clearTimeout(saveTimer); saveTimer = window.setTimeout(persistDraft, 450); }
function restoreDraft(): void {
  if (!editor) return;
  try {
    const saved = JSON.parse(localStorage.getItem(draftKey) ?? "null") as { page?: PageSize; documentZoom?: number; navigationCollapsed?: boolean } | null;
    // A new app window must always start as a blank document.  Retain only
    // harmless interface preferences, never the previous document or path.
    if (saved?.page) page = saved.page;
    if (saved?.documentZoom) documentZoom = Math.max(.6, Math.min(1.8, saved.documentZoom));
    navigationCollapsed = saved?.navigationCollapsed === true;
  } catch { localStorage.removeItem(draftKey); }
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
  activePrimary = item.heading;
  activeHeading = item.heading;
  editor?.querySelectorAll(".navigation-target").forEach((element) => element.classList.remove("navigation-target"));
  item.heading.classList.add("navigation-target");
  scrollHeadingVertically(item.heading);
  refreshNavigation();
}
function focusSecondaryHeading(item: OutlineItem): void {
  editor?.querySelectorAll(".navigation-target").forEach((element) => element.classList.remove("navigation-target"));
  item.heading.classList.add("navigation-target");
  scrollHeadingVertically(item.heading);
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
function applyPage(): void { if (!editor) return; editor.style.width = `${Math.round(page.widthMm * 96 / 25.4)}px`; editor.style.minHeight = `${Math.round(page.heightMm * 96 / 25.4)}px`; editor.style.setProperty("--document-zoom", String(documentZoom)); if (pageWidth) pageWidth.value = String(page.widthMm); if (pageHeight) pageHeight.value = String(page.heightMm); const preset = `${page.widthMm}x${page.heightMm}`; if (pagePreset) { pagePreset.value = [...pagePreset.options].some((option) => option.value === preset) ? preset : "custom"; } if (pageFields) pageFields.hidden = pagePreset?.value !== "custom"; }
function setPage(next: PageSize): void { page = { widthMm: Math.max(50, Math.min(1000, Number(next.widthMm) || 210)), heightMm: Math.max(50, Math.min(1000, Number(next.heightMm) || 297)) }; applyPage(); scheduleSave(); }
function rememberEditorSelection(): void {
  const selection = window.getSelection();
  if (!editor || !selection?.rangeCount) return;
  const range = selection.getRangeAt(0);
  if (editor.contains(range.startContainer)) lastEditorSelection = range.cloneRange();
}
function restoreEditorSelection(): void {
  if (!lastEditorSelection) return;
  const selection = window.getSelection();
  selection?.removeAllRanges();
  selection?.addRange(lastEditorSelection);
}
function currentEditorBlock(): HTMLElement | null {
  const selection = window.getSelection();
  if (!editor || !selection?.rangeCount) return null;
  let node: Node | null = selection.getRangeAt(0).startContainer;
  while (node && node.parentNode !== editor) node = node.parentNode;
  return node instanceof HTMLElement ? node : null;
}
function editorBlockForNode(node: Node | null): HTMLElement | null {
  if (!editor) return null;
  const element = node instanceof Element ? node : node?.parentElement;
  const block = element?.closest("p,h1,h2,h3,h4,h5,h6");
  return block instanceof HTMLElement && block.parentElement === editor ? block : null;
}
function syncStyleSelectorToCursor(fallbackBlock: HTMLElement | null = null): void {
  const block = currentEditorBlock() ?? fallbackBlock;
  if (!styleSelector || !block) return;
  const tag = block.tagName.toLowerCase();
  if (["p", "h1", "h2", "h3", "h4", "h5", "h6"].includes(tag)) styleSelector.value = tag;
}
function setStyle(): void {
  if (!styleSelector || !editor) return;
  const targetStyle = styleSelector.value;
  applyingStyle = true;
  try {
    restoreEditorSelection();
    editor.focus();
    document.execCommand("formatBlock", false, targetStyle);
    rememberEditorSelection();
    refresh();
  } finally {
    applyingStyle = false;
  }
}
function renderStyleSelector(): void { if (!styleSelector) return; styleSelector.replaceChildren(...[["p","正文"],["h1","一级标题"],["h2","二级标题"],["h3","三级标题"],["h4","四级标题"],["h5","五级标题"],["h6","六级标题"]].map(([value, label]) => { const option = document.createElement("option"); option.value = value; option.textContent = label; return option; })); }
function createTable(rows: string[][]): HTMLTableElement { const table = document.createElement("table"); const body = document.createElement("tbody"); rows.forEach((row) => { const tr = document.createElement("tr"); row.forEach((value) => { const cell = document.createElement("td"); cell.textContent = value; tr.append(cell); }); body.append(tr); }); table.append(body); return table; }
function createList(ordered: boolean, items: string[]): HTMLElement { const list = document.createElement(ordered ? "ol" : "ul"); items.forEach((value) => { const item = document.createElement("li"); item.textContent = value; list.append(item); }); return list; }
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
async function openDocx(path?: string): Promise<void> { const bridge = nativeBridge(); if (!bridge || !editor) return setStatus("桌面桥接不可用"); try { const response = await (path ? bridge.openDocxAtPath(path) : bridge.openDocx()); if (!response) return; const parsed = JSON.parse(response) as { blocks?: EditorBlock[]; page?: PageSize; path?: string }; if (!parsed.blocks?.length) throw new Error("文档没有可编辑区块"); editor.replaceChildren(...parsed.blocks.map((block) => { if (block.kind === "table") return createTable(block.rows); if (block.kind === "list") return createList(block.ordered, block.items); const element = document.createElement(block.kind === "heading" ? `h${Math.min(6, Math.max(1, block.level))}` : "p"); element.textContent = normalizeImportedText(block.text); return element; })); page = parsed.page ?? page; documentPath = parsed.path ?? null; setDocumentWindowTitle(documentPath); activePrimary = null; activeHeading = null; allBodyCollapsed = false; editor.scrollTop = 0; applyPage(); refresh(); setStatus("已打开"); } catch (error) { setStatus(`打开失败：${error instanceof Error ? error.message : "未知错误"}`); } }
async function saveDocx(): Promise<void> { const bridge = nativeBridge(); if (!bridge) return setStatus("桌面桥接不可用"); try { setStatus("正在保存…"); const response = await bridge.saveDocx(JSON.stringify({ blocks: documentBlocks(), page }), documentPath ?? ""); if (!response) return; const parsed = JSON.parse(response) as { saved?: string }; documentPath = parsed.saved ?? documentPath; setDocumentWindowTitle(documentPath); setStatus("已保存"); } catch (error) { setStatus(`保存失败：${error instanceof Error ? error.message : "未知错误"}`); } }
async function openDocxInNewWindow(): Promise<void> { const bridge = nativeBridge(); if (!bridge) return setStatus("桌面桥接不可用"); try { const response = await bridge.openDocxInNewWindow(); if (!response) return; setStatus("已在新窗口打开"); } catch (error) { setStatus(`新窗口打开失败：${error instanceof Error ? error.message : "未知错误"}`); } }
async function openInitialDocx(): Promise<void> { const path = await nativeBridge()?.initialDocumentPath(); if (path) await openDocx(path); }
function showResourceStats(data: { systemCpuPercent: number; systemMemoryUsedBytes: number; systemMemoryTotalBytes: number }): void { if (monitorState) monitorState.textContent = `CPU ${data.systemCpuPercent.toFixed(0)}% · 内存 ${(data.systemMemoryUsedBytes / data.systemMemoryTotalBytes * 100).toFixed(0)}%`; }
async function refreshResources(): Promise<void> { if (receivedResourceHeartbeat) return; const bridge = nativeBridge(); if (!monitorState) return; if (!bridge) { monitorState.textContent = "资源监控：连接中"; return; } try { showResourceStats(JSON.parse(await bridge.runtimeStats()) as { systemCpuPercent: number; systemMemoryUsedBytes: number; systemMemoryTotalBytes: number }); } catch { monitorState.textContent = "资源监控：正在连接"; } }

document.querySelector("#open-docx-button")?.addEventListener("click", () => void openDocx()); document.querySelector("#open-docx-new-window-button")?.addEventListener("click", () => void openDocxInNewWindow()); document.querySelector("#save-docx-button")?.addEventListener("click", () => void saveDocx());
findReplaceToggle?.addEventListener("click", () => { if (!findReplacePanel) return; const open = findReplacePanel.hidden; findReplacePanel.hidden = !open; findReplaceToggle.setAttribute("aria-expanded", String(open)); if (open) findText?.focus(); });
document.querySelector("#find-previous")?.addEventListener("click", () => findMatch(true));
document.querySelector("#find-next")?.addEventListener("click", () => findMatch());
document.querySelector("#replace-current")?.addEventListener("click", replaceCurrentMatch);
document.querySelector("#replace-all")?.addEventListener("click", replaceAllMatches);
findText?.addEventListener("keydown", (event) => { if (event.key === "Enter") { event.preventDefault(); findMatch(event.shiftKey); } });
styleSelector?.addEventListener("pointerdown", rememberEditorSelection);
styleSelector?.addEventListener("change", setStyle);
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
document.addEventListener("selectionchange", () => { rememberEditorSelection(); if (!applyingStyle) syncStyleSelectorToCursor(); });
[[primaryMin,"min"],[primaryMax,"max"],[secondaryMin,"secondaryMin"],[secondaryMax,"secondaryMax"]].forEach(([select, role]) => (select as HTMLSelectElement | null)?.addEventListener("change", () => { const value = Number((select as HTMLSelectElement).value); if (role === "min") primaryRange.min = value; if (role === "max") primaryRange.max = value; if (role === "secondaryMin") secondaryRange.min = value; if (role === "secondaryMax") secondaryRange.max = value; syncRangeControls(); refreshNavigation(); }));
navigationScopeToggle?.addEventListener("click", () => { scopeNavigationToActiveHeading = !scopeNavigationToActiveHeading; syncRangeControls(); refreshNavigation(); });
pagePreset?.addEventListener("change", () => { if (pagePreset.value === "custom") { pageFields!.hidden = false; return; } const [widthMm, heightMm] = pagePreset.value.split("x").map(Number); setPage({ widthMm, heightMm }); });
[pageWidth, pageHeight].forEach((input) => input?.addEventListener("change", () => setPage({ widthMm: Number(pageWidth?.value), heightMm: Number(pageHeight?.value) })));
bodyFoldToggle?.addEventListener("click", () => { if (allBodyCollapsed) { allBodyCollapsed = false; globallyExpandedSections.clear(); editor?.querySelectorAll(".section-collapsed").forEach((heading) => heading.classList.remove("section-collapsed")); } else { allBodyCollapsed = true; globallyExpandedSections.clear(); } applyBodyFolding(); syncBodyFoldToggle(); scheduleSave(); });
navigationToggle?.addEventListener("click", () => { navigationCollapsed = !navigationCollapsed; syncNavigationToggle(); scheduleSave(); });
document.querySelector("#resource-clean")?.addEventListener("click", async () => { const bridge = nativeBridge(); if (!bridge || !monitorState) return; monitorState.textContent = "正在清理应用与系统工作集…"; try { const result = JSON.parse(await bridge.cleanupGlobalResources()) as { applicationCleanedCount?: number; systemCleanedCount?: number; cleanedCount?: number }; const systemCount = result.systemCleanedCount ?? result.cleanedCount ?? 0; monitorState.textContent = `已清理：应用 ${result.applicationCleanedCount ?? 0} · 系统 ${systemCount} 个工作集`; } catch { monitorState.textContent = "资源清理失败"; } });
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
      return;
    }
    target.classList.toggle("section-collapsed");
    applyBodyFolding();
    scheduleSave();
    return;
  }
  clearNavigationTarget();
});
const webviewEvents = (window as Window & { chrome?: { webview?: { addEventListener?: (type: string, listener: (event: MessageEvent<{ type?: string; data?: { systemCpuPercent: number; systemMemoryUsedBytes: number; systemMemoryTotalBytes: number } }>) => void) => void } } }).chrome?.webview;
webviewEvents?.addEventListener?.("message", (event) => { if (event.data?.type !== "runtime-stats" || !event.data.data) return; receivedResourceHeartbeat = true; showResourceStats(event.data.data); });
document.addEventListener("keydown", (event) => { if (!event.ctrlKey) return; if (event.key.toLowerCase() === "s") { event.preventDefault(); void saveDocx(); } if (event.key === "ArrowUp" || event.key === "ArrowDown") { const selection = window.getSelection(); const range = selection?.rangeCount ? selection.getRangeAt(0) : null; const headings = range && editor ? [...editor.children].filter((child): child is HTMLElement => headingLevel(child) > 0 && range.intersectsNode(child)) : []; if (!headings.length) return; event.preventDefault(); headings.forEach((heading) => { const next = Math.max(1, Math.min(6, headingLevel(heading) + (event.key === "ArrowUp" ? -1 : 1))); if (next === headingLevel(heading)) return; const replacement = document.createElement(`h${next}`); replacement.append(...heading.childNodes); heading.replaceWith(replacement); }); refresh(); } });

renderStyleSelector(); syncRangeControls(); restoreDraft(); syncNavigationToggle(); applyPage(); refresh(); void openInitialDocx(); void refreshResources(); window.setInterval(() => void refreshResources(), 10000);
