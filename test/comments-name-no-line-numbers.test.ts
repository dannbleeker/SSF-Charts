import { expect, it } from "vitest";
import { readdirSync, readFileSync } from "node:fs";
import { join } from "node:path";

/** "See chart.ts line 120" is wrong after the next edit above it: a comment names the function, which a search finds. */
it("no comment points at a line number of another file", () => {
  const files = ["src", "scripts", "test", "skill/scripts"].flatMap((dir) =>
    readdirSync(dir, { recursive: true, encoding: "utf8" })
      .filter((f) => /\.(ts|mjs)$/.test(f))
      .map((f) => join(dir, f)),
  );
  const found = files.flatMap((f) =>
    readFileSync(f, "utf8")
      .split("\n")
      .filter((line) => /^\s*(\/\/|\/?\*)/.test(line) && /\.(ts|mjs):\d+/.test(line))
      // A stack trace, or the spelling of a range that a tool accepts, is quoted as it is.
      .filter((line) => !/^\s*\*\s+at |:\d+[-:]\d+/.test(line))
      .map((line) => `${f}: ${line.trim()}`),
  );
  expect(found).toEqual([]);
});
