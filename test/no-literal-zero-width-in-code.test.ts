import { describe, expect, it } from "vitest";
import { readdirSync, readFileSync, statSync } from "fs";
import { join } from "path";

/** A zero-width or bidi control written as itself cannot be seen in a review: code spells it as an escape. */
const INVISIBLE = new RegExp("[\\u200B-\\u200F\\u2060-\\u2064\\uFEFF\\u00AD\\u202A-\\u202E\\u2066-\\u2069\\u180E]");

function sources(dir: string): string[] {
  return readdirSync(dir).flatMap((name) => {
    const path = join(dir, name);
    return statSync(path).isDirectory() ? sources(path) : /\.(ts|mjs)$/.test(name) ? [path] : [];
  });
}

describe("source files", () => {
  it("hold no literal zero-width character in code", () => {
    const found: string[] = [];
    for (const file of sources("src"))
      readFileSync(file, "utf8")
        .split("\n")
        .forEach((line, i) => {
          // A comment may quote a joined emoji; code may not.
          if (INVISIBLE.test(line) && !/^\s*(\*|\/\/|\/\*)/.test(line)) found.push(`${file}:${i + 1}`);
        });
    expect(found).toEqual([]);
  });
});
