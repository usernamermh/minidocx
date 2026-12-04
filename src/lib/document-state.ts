export type DocumentStatusKind = "saved" | "dirty" | "saving";

export const documentStatusLabels: Record<DocumentStatusKind, string> = {
  saved: "（已保存）",
  dirty: "（改动未保存）",
  saving: "（正在保存）",
};

export function documentStatusLabel(kind: DocumentStatusKind): string {
  return documentStatusLabels[kind];
}
