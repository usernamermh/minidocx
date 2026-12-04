// The saved baseline is the content actually submitted to the DOCX writer,
// not a browser draft or whatever happens to be in the editor on completion.
export class DocumentSaveState {
  private savedSnapshot = "";
  private currentSnapshot = "";

  get isDirty(): boolean { return this.currentSnapshot !== this.savedSnapshot; }

  update(snapshot: string): void { this.currentSnapshot = snapshot; }

  markSaved(snapshot: string): void { this.savedSnapshot = snapshot; }

  reset(snapshot: string): void {
    this.savedSnapshot = snapshot;
    this.currentSnapshot = snapshot;
  }
}

export function documentWindowTitle(path: string | null, isDirty: boolean): string {
  return `${path || "轻文档"}${isDirty ? "（未保存）" : ""}`;
}
