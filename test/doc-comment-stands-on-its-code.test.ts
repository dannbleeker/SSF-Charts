import { describe, expect, it } from "vitest";
import { readFileSync, readdirSync } from "node:fs";
import { join } from "node:path";

/**
 * A function added between another one and its doc comment takes that comment for its own, and the other is left without: two doc
 * comments one after the other. There were 72 such pairs before anyone counted, and a blank line between two hid a dozen more.
 * The first comment of a file may describe the file; a note that belongs to no code is a plain comment.
 */
const files = (dir: string): string[] =>
  readdirSync(dir, { withFileTypes: true }).flatMap((e) =>
    e.isDirectory() ? files(join(dir, e.name)) : /\.(ts|mjs)$/.test(e.name) ? [join(dir, e.name)] : [],
  );

/** Nothing but comments and imports so far. */
const headOfFile = (before: string) =>
  !before
    .replace(/\/\*[^]*?\*\/|\/\/.*|^#!.*/g, "")
    .replace(/^import\b[^;]*;/gm, "")
    .trim();

describe("doc comments", () => {
  it("none stands on top of another", () => {
    const found = ["src", "scripts", "skill/scripts"].flatMap(files).flatMap((f) => {
      const text = readFileSync(f, "utf8").replace(/\r/g, "");
      return [...text.matchAll(/^[ \t]*\/\*\*(?:(?!\*\/)[^])*\*\/\n\s*(?=\/\*\*)/gm)]
        .filter((m) => !headOfFile(text.slice(0, m.index)))
        .map((m) => `${f}:${text.slice(0, m.index).split("\n").length}`);
    });
    expect(found).toEqual([]);
  });
});
