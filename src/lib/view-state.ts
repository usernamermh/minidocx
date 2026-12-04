// Per-document view state: which heading the main navigation selected, how far
// the page was scrolled, and which sections were folded. Stored under a key
// derived from the document path so reopening the same file restores it.
export type HeadingIdentity = { index: number; level: number; text: string };

export type DocumentViewState = {
  heading?: HeadingIdentity;
  scrollTop?: number;
  allBodyCollapsed?: boolean;
  collapsedSections?: HeadingIdentity[];
};

const viewStatePrefix = "light-docx-view-v1:";

export function normalizeViewKey(path: string): string {
  return viewStatePrefix + path.trim().toLowerCase();
}

function isHeadingIdentity(value: unknown): value is HeadingIdentity {
  if (!value || typeof value !== "object") return false;
  const candidate = value as Record<string, unknown>;
  return Number.isInteger(candidate.index) && Number.isInteger(candidate.level) && typeof candidate.text === "string";
}

export function parseViewState(raw: string | null): DocumentViewState | null {
  if (!raw) return null;
  try {
    const parsed = JSON.parse(raw) as Record<string, unknown> | null;
    if (!parsed || typeof parsed !== "object" || Array.isArray(parsed)) return null;
    const state: DocumentViewState = {};
    if (isHeadingIdentity(parsed.heading)) state.heading = parsed.heading as HeadingIdentity;
    if (typeof parsed.scrollTop === "number" && Number.isFinite(parsed.scrollTop)) state.scrollTop = Math.max(0, parsed.scrollTop);
    if (typeof parsed.allBodyCollapsed === "boolean") state.allBodyCollapsed = parsed.allBodyCollapsed;
    if (Array.isArray(parsed.collapsedSections)) state.collapsedSections = parsed.collapsedSections.filter(isHeadingIdentity) as HeadingIdentity[];
    return state;
  } catch {
    return null;
  }
}

/**
 * The saved index can shift after the document is edited elsewhere, so an exact
 * index match is preferred; falling back to level + text finds the same
 * heading even when whole sections were inserted or removed above it.
 */
export function matchHeadingIndex(candidates: HeadingIdentity[], identity: HeadingIdentity | undefined): number | null {
  if (!identity) return null;
  const exact = candidates.find((candidate) => candidate.index === identity.index && candidate.level === identity.level && candidate.text === identity.text);
  if (exact) return exact.index;
  const byText = candidates.find((candidate) => candidate.level === identity.level && candidate.text === identity.text);
  return byText ? byText.index : null;
}
