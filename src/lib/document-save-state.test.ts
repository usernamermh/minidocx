import { describe, expect, it } from "vitest";
import { DocumentSaveState, documentWindowTitle } from "./document-save-state";

const initial = JSON.stringify({ blocks: [{ kind: "paragraph", text: "原文" }], page: { widthMm: 210, heightMm: 297 } });
const edited = JSON.stringify({ blocks: [{ kind: "paragraph", text: "修改后" }], page: { widthMm: 210, heightMm: 297 } });

describe("document save state", () => {
  it("starts clean after opening a document", () => {
    const state = new DocumentSaveState();
    state.reset(initial);
    expect(state.isDirty).toBe(false);
  });

  it("tracks edits and clears the marker after a successful save", () => {
    const state = new DocumentSaveState();
    state.reset(initial);
    state.update(edited);
    expect(state.isDirty).toBe(true);
    state.markSaved(edited);
    expect(state.isDirty).toBe(false);
  });

  it("becomes clean when edits are undone back to the saved content", () => {
    const state = new DocumentSaveState();
    state.reset(initial);
    state.update(edited);
    state.update(initial);
    expect(state.isDirty).toBe(false);
  });

  it("keeps edits made while a previous version was being saved dirty", () => {
    const state = new DocumentSaveState();
    state.reset(initial);
    state.update(edited);
    const submitted = edited;
    state.update(`${edited}new edit`);
    state.markSaved(submitted);
    expect(state.isDirty).toBe(true);
  });

  it("does not clear edits when saving is cancelled, fails or only a draft is stored", () => {
    const state = new DocumentSaveState();
    state.reset(initial);
    state.update(edited);
    // No successful DOCX acknowledgement means no markSaved call.
    state.update(edited);
    expect(state.isDirty).toBe(true);
  });

  it("tracks page size changes and starts clean for a newly opened file", () => {
    const state = new DocumentSaveState();
    state.reset(initial);
    state.update(initial.replace("210", "148"));
    expect(state.isDirty).toBe(true);
    state.reset(edited);
    expect(state.isDirty).toBe(false);
  });
});

describe("document window title", () => {
  it("only appends the unsaved marker when dirty", () => {
    const path = "E:\\文档\\测试.docx";
    expect(documentWindowTitle(path, false)).toBe(path);
    expect(documentWindowTitle(path, true)).toBe(`${path}（未保存）`);
  });

  it("also supports untitled documents without showing a saved label", () => {
    expect(documentWindowTitle(null, false)).toBe("轻文档");
    expect(documentWindowTitle(null, true)).toBe("轻文档（未保存）");
  });
});
