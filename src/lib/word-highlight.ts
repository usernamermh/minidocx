const WORD_CHARACTER = /[\p{L}\p{N}_]/u;

function isWordCharacter(character: string): boolean {
  return character.length > 0 && WORD_CHARACTER.test(character);
}

/**
 * Return the start indices of every whole-word match of `word` in `text`.
 *
 * Matching is case-insensitive and respects word boundaries: a match only
 * counts when the characters directly before and after it are not letters,
 * digits, or underscores, so highlighting "reward" does not light up
 * "rewarding".
 */
export function findWordOccurrences(text: string, word: string): number[] {
  if (!word || !text) return [];
  const needle = word.toLocaleLowerCase();
  const lower = text.toLocaleLowerCase();
  const indices: number[] = [];
  let start = 0;
  while (start + needle.length <= text.length) {
    const index = lower.indexOf(needle, start);
    if (index < 0) break;
    const before = index > 0 ? text[index - 1] : "";
    const after = index + needle.length < text.length ? text[index + needle.length] : "";
    if (!isWordCharacter(before) && !isWordCharacter(after)) indices.push(index);
    start = index + needle.length;
  }
  return indices;
}
