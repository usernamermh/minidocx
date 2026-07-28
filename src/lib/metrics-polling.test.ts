import { describe, expect, it } from "vitest";
import { shouldPollMetrics } from "./metrics-polling";

describe("shouldPollMetrics", () => {
  it("does not wake the application when monitoring is disabled", () => {
    expect(shouldPollMetrics({ enabled: false, visible: true, hasDocument: true })).toBe(false);
  });

  it("does not wake the application while its window is hidden", () => {
    expect(shouldPollMetrics({ enabled: true, visible: false, hasDocument: true })).toBe(false);
  });

  it("samples only when monitoring is enabled, visible, and a document is open", () => {
    expect(shouldPollMetrics({ enabled: true, visible: true, hasDocument: true })).toBe(true);
  });
});
