import { describe, expect, it } from "vitest";
import { documentStatusLabel, documentStatusLabels } from "./document-state";

describe("document status labels", () => {
  it("uses the exact wording requested for the window-top indicator", () => {
    expect(documentStatusLabel("dirty")).toBe("（改动未保存）");
    expect(documentStatusLabel("saved")).toBe("（已保存）");
    expect(documentStatusLabel("saving")).toBe("（正在保存）");
  });

  it("exposes all three states through the label map", () => {
    expect(Object.keys(documentStatusLabels).sort()).toEqual(["dirty", "saved", "saving"]);
  });
});
