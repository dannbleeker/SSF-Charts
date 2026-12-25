import { describe, expect, it } from "vitest";
import { spawnSync } from "node:child_process";
import { mkdtempSync, writeFileSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";

/**
 * A name out of a config is quoted in a note on stderr, and JSON.stringify leaves U+007F to U+009F (U+009B is an 8-bit CSI)
 * and the direction overrides raw: a terminal that honours them runs or reorders what the file said. Both render scripts
 * write those as \uXXXX in every note and error that repeats the input.
 */
const dir = mkdtempSync(join(tmpdir(), "pc-ctl-"));
const NASTY = "\u009b31m‮evil⁦\u007f\u0085";
const NASTY_OUT = "\\u009b31m\\u202eevil\\u2066\\u007f\\u0085";
const data = { categories: ["A", "B"], series: [{ name: "S", values: [3, 1] }] };
const input = (cfgs: unknown) => {
  const f = join(dir, `c${Math.random().toString(36).slice(2)}.json`);
  writeFileSync(f, JSON.stringify(cfgs));
  return f;
};
const SCRIPTS: [string, (input: string) => string[]][] = [
  ["render-pptx.mjs", (i) => ["skill/scripts/render-pptx.mjs", i, join(dir, "o.pptx")]],
  ["render-batch.mjs", (i) => ["scripts/render-batch.mjs", i, join(dir, "svg" + Math.random())]],
];
const CONTROL = /[\u007f-\u009f‪-‮⁦-⁩]/;

describe.each(SCRIPTS)("%s", (_name, args) => {
  const stderrOf = (cfgs: unknown) => spawnSync(process.execPath, args(input(cfgs)), { encoding: "utf8" }).stderr;

  it("escapes a kind, a chapter, a blank cell, a series name and an unmatched tile", () => {
    const out = stderrOf([
      { kind: NASTY, data },
      { kind: "agenda", chapters: [{}, NASTY], highlight: NASTY },
      { kind: "agenda", chapters: NASTY },
      { kind: "pie", data: { categories: ["A", NASTY], series: [{ name: NASTY, values: [3, NASTY] }] } },
      { kind: "gantt", data: { categories: ["A"], series: [{ name: NASTY, values: [1] }] } },
      { kind: "tilemap", data: { categories: ["CA", NASTY], series: [{ name: "S", values: [1, 2] }] } },
      { kind: "pie", data: { categories: ["A"], series: [{ name: "S", values: [NASTY] }] } },
    ]);
    expect(out).not.toMatch(CONTROL);
    expect(out).toContain(NASTY_OUT);
  });

  it("escapes a key and a parse error that quote the file", () => {
    const wrapped = stderrOf({ [NASTY]: [] });
    expect(wrapped).not.toMatch(CONTROL);
    expect(wrapped).toContain(NASTY_OUT);
    const f = join(dir, "bad.json");
    writeFileSync(f, `{"a": "${NASTY}" x}`);
    const parse = spawnSync(process.execPath, args(f), { encoding: "utf8" }).stderr;
    expect(parse).not.toMatch(CONTROL);
  });
});
