import { readdirSync, readFileSync } from "node:fs";
import { join } from "node:path";
import { expect, it } from "vitest";

/** A custom property nothing asks for is a colour to keep in two themes for no reader. */
it("every custom property of the pane's style sheet is asked for", () => {
  const css = readFileSync("src/taskpane/taskpane.css", "utf8");
  const read = (dir: string) =>
    readdirSync(dir)
      .filter((f) => /\.(ts|html|css)$/.test(f))
      .map((f) => readFileSync(join(dir, f), "utf8"));
  const all = [...read("src/taskpane"), ...read("src/excel")].join("\n");
  const given = new Set([...css.matchAll(/^\s*(--[\w-]+):/gm)].map((m) => m[1]));
  expect(given.size).toBeGreaterThan(20);
  expect([...given].filter((name) => !all.includes(`var(${name}`))).toEqual([]);
});
