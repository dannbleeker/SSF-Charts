import { describe, expect, it } from "vitest";
import { readFileSync, readdirSync } from "node:fs";
import { join } from "node:path";

/**
 * A function added between another one and its doc comment takes that comment for its own, and the other is left without: two doc
 * comments one straight after the other. There were 72 such pairs before anyone counted.
 */
const files = (dir: string): string[] =>
  readdirSync(dir, { withFileTypes: true }).flatMap((e) =>
    e.isDirectory() ? files(join(dir, e.name)) : /\.(ts|mjs)$/.test(e.name) ? [join(dir, e.name)] : [],
  );

describe("doc comments", () => {
  it("none stands straight on top of another", () => {
    const found = ["src", "scripts", "skill/scripts"].flatMap(files).flatMap((f) => {
      const lines = readFileSync(f, "utf8").split(/\r?\n/);
      return lines.flatMap((l, i) =>
        i && l.startsWith("/**") && /\*\/\s*$/.test(lines[i - 1]) ? [`${f}:${i + 1}`] : [],
      );
    });
    expect(found).toEqual([]);
  });
});
