import { describe, expect, it } from "vitest";
import { findWordOccurrences } from "./word-highlight";

describe("findWordOccurrences", () => {
  it("finds whole-word matches case-insensitively", () => {
    expect(findWordOccurrences("reward Reward REWARD", "reward")).toEqual([0, 7, 14]);
  });

  it("does not match inside a longer word", () => {
    expect(findWordOccurrences("rewarding is a reward", "reward")).toEqual([15]);
  });

  it("treats punctuation and spaces as word boundaries", () => {
    expect(findWordOccurrences("(reward) reward, reward.", "reward")).toEqual([1, 9, 17]);
  });

  it("matches Chinese text runs", () => {
    expect(findWordOccurrences("采样失败；采样失败", "采样失败")).toEqual([0, 5]);
  });

  it("returns nothing for an empty word or text", () => {
    expect(findWordOccurrences("abc", "")).toEqual([]);
    expect(findWordOccurrences("", "abc")).toEqual([]);
  });
});
