import { beforeAll, describe, expect, it } from "vitest";
import { spawnSync } from "node:child_process";
import { existsSync, mkdtempSync, readdirSync, readFileSync, writeFileSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";
import JSZip from "jszip";

/**
 * Both shipped renderers, on an agenda:
 * - `chapters` that is not a list, an empty list, or no `chapters` at all (a misspelled key) is refused in plain words,
 *   with or without `highlight` (it was "use a whole number from -1 to -1", or an empty slide without a word);
 * - a title that is an object is drawn blank with a note, as a chart's is, and is not "[object Object]" on the slide
 *   or in a file name.
 */
const LIB = "dist-lib/ssf-charts.js";
beforeAll(() => {
  if (existsSync(LIB) && readFileSync(LIB, "utf8").includes("noMarksReason")) return;
  const r = spawnSync(process.execPath, ["node_modules/vite/bin/vite.js", "build", "--config", "vite.config.lib.ts"], {
    encoding: "utf8",
  });
  if (r.status !== 0) throw new Error(`build:lib failed: ${r.stderr}`);
}, 180_000);

const dir = mkdtempSync(join(tmpdir(), "pc-agenda-"));
let n = 0;
const SCRIPTS = [
  ["render-pptx.mjs", "skill/scripts/render-pptx.mjs", "pptx"],
  ["render-batch.mjs", "scripts/render-batch.mjs", "svg"],
] as const;

function run(script: string, ext: string, configs: unknown[]) {
  const id = `a${n++}`;
  const file = join(dir, `${id}.json`);
  const out = ext === "pptx" ? join(dir, `${id}.pptx`) : join(dir, `${id}-svg`);
  writeFileSync(file, JSON.stringify(configs));
  const r = spawnSync(process.execPath, [script, file, out], { encoding: "utf8" });
  const lines = r.stderr.split("\n");
  return {
    status: r.status,
    out,
    stderr: r.stderr,
    line: (i: number) => lines.filter((l) => l.startsWith(`chart ${i + 1}:`)).join("\n"),
  };
}

describe.each(SCRIPTS)("%s", (_name, script, ext) => {
  it("refuses chapters that are no list, an empty list, or none, in plain words", () => {
    const r = run(script, ext, [
      { kind: "agenda", chapters: "Findings" },
      { kind: "agenda", chapters: "Findings", highlight: 0 },
      { kind: "agenda", chapters: [] },
      { kind: "agenda", chapters: [], highlight: 0 },
      { kind: "agenda", chapter: ["Findings"] },
      { kind: "agenda", chapters: null },
      { kind: "agenda", chapters: ["Findings"], highlight: 0 },
    ]);
    expect(r.status).toBe(1);
    for (const i of [0, 1]) expect(r.line(i), `${i}`).toContain('"chapters" is "Findings", not a list');
    for (const i of [2, 3])
      expect(r.line(i), `${i}`).toContain('the agenda has no chapters: "chapters" is an empty list');
    expect(r.line(4)).toContain('the agenda has no "chapters"');
    expect(r.line(5)).toContain('"chapters" is null, not a list');
    expect(r.line(6)).toBe("");
    expect(r.stderr).not.toContain("whole number from -1 to -1");
  });

  it("draws an agenda title that is an object blank, with a note", async () => {
    const r = run(script, ext, [{ kind: "agenda", chapters: ["Findings", "Next"], title: { text: "Plan" } }]);
    expect(r.status).toBe(0);
    expect(r.line(0)).toContain("the title could not be read as text");
    if (ext === "svg") {
      const files = readdirSync(r.out);
      expect(files).toEqual(["01-agenda.svg"]);
      expect(readFileSync(join(r.out, files[0]), "utf8")).not.toContain("[object Object]");
    } else {
      const zip = await JSZip.loadAsync(readFileSync(r.out));
      const slide = await zip.file("ppt/slides/slide1.xml")!.async("string");
      expect(slide).not.toContain("[object Object]");
      expect(slide).toContain("Findings");
    }
  });
});

describe("render-batch file names", () => {
  it("a chart whose title is an object is named for its kind, not '[object Object]'", () => {
    const r = run("scripts/render-batch.mjs", "svg", [
      {
        kind: "pie",
        title: { text: "Plan" },
        data: { categories: ["a", "b"], series: [{ name: "s", values: [1, 2] }] },
      },
    ]);
    expect(r.status).toBe(0);
    expect(readdirSync(r.out)).toEqual(["01-pie.svg"]);
  });
});
