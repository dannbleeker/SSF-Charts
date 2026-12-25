import { describe, expect, it } from "vitest";
import { EN } from "../src/taskpane/i18n";

/**
 * A COUNT THAT CAN BE 1 NEEDS A SINGULAR SENTENCE.
 *
 * "{n} categories" said "1 categories" for a sheet of one category. Every sentence of the catalogue that puts a placeholder before a
 * plural noun either has a partner that says "1 <noun>" (the pair `tn` picks between, or a counted phrase such as "1 category"), or
 * is listed here with the reason its count can never be 1. A new sentence of that shape is a red test until one of the two is true.
 */
const NOT_NOUNS = new Set(["is", "was", "has", "this", "comes", "as", "its", "yes", "does", "series"]);

/** "categories" -> "category", "charts" -> "chart"; a word that is not a plural in "s" has none. */
function singularOf(word: string): string | null {
  if (!/s$/.test(word) || NOT_NOUNS.has(word)) return null;
  return /ies$/.test(word) ? word.replace(/ies$/, "y") : word.slice(0, -1);
}

/** Sentences whose count is a limit, or is more than one by what the sentence says. Key start -> why. */
const COUNT_IS_NEVER_ONE: Record<string, string> = {
  "Style imported — its palette of {n} colours was cut":
    "{n} is the palette's length, and it was cut, so it is past the limit",
  "Its palette of {n} colours was cut": "{n} is the palette's length, and it was cut, so it is past the limit",
  "Inserted the first {max} chapters": "{max} is the agenda limit (a constant)",
  "Inserted the first {max} steps": "{max} is the process-flow limit (a constant)",
};

/** Every placeholder placed before a plural noun that has no "1 <noun>" partner, and the listed reasons that covered some. */
function walk(): { unexplained: string[]; used: Set<string> } {
  const keys = Object.keys(EN);
  const unexplained: string[] = [];
  const used = new Set<string>();
  for (const key of keys) {
    for (const m of key.matchAll(/\{(\w+)\}\s+([a-z]+)\b/g)) {
      const singular = singularOf(m[2]);
      if (!singular) continue;
      const partner = new RegExp(`\\b1 ${singular}\\b`);
      if (keys.some((other) => partner.test(other))) continue;
      const reason = Object.keys(COUNT_IS_NEVER_ONE).find((start) => key.startsWith(start));
      if (reason) used.add(reason);
      else unexplained.push(`{${m[1]}} ${m[2]}: ${key.slice(0, 90)}`);
    }
  }
  return { unexplained, used };
}

describe("the English catalogue", () => {
  it("has a singular partner for every count placed before a plural noun, or a reason it is never 1", () => {
    expect(walk().unexplained).toEqual([]);
  });

  it("does not list a reason that no sentence needs any more", () => {
    expect([...walk().used].sort()).toEqual(Object.keys(COUNT_IS_NEVER_ONE).sort());
  });
});
