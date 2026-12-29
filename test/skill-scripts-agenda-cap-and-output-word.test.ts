import { beforeAll, describe, expect, it } from "vitest";
import { spawnSync } from "node:child_process";
import { existsSync, mkdtempSync, readFileSync, readdirSync, writeFileSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";

/**
 * Both shipped renderers (render-pptx.mjs, and render-batch.mjs which ships as render-svg.mjs):
 * - an agenda of more than 16 chapters was cut without a word, and "one slide per chapter" past the 16th made slides
 *   that highlight nothing;
 * - any word in the output place was the file name, so `c.json -o deck.pptx` wrote a file called "-o", and an output
 *   equal to the input overwrote the config.
 */

const LIB = "dist-lib/ssf-charts.js";
beforeAll(() => {
  if (existsSync(LIB) && readFileSync(LIB, "utf8").includes("AGENDA_MAX_CHAPTERS")) return;
  const r = spawnSync(process.execPath, ["node_modules/vite/bin/vite.js", "build", "--config", "vite.config.lib.ts"], {
    encoding: "utf8",
  });
  if (r.status !== 0) throw new Error(`build:lib failed: ${r.stderr}`);
}, 180_000);

const dir = mkdtempSync(join(tmpdir(), "pc-agenda-cap-"));
const write = (name: string, value: unknown) => {
  const file = join(dir, name);
  writeFileSync(file, JSON.stringify(value));
  return file;
};
const run = (args: string[]) => spawnSync(process.execPath, args, { encoding: "utf8", cwd: process.cwd() });
const chapters = (n: number) => Array.from({ length: n }, (_, i) => `Chapter ${i + 1}`);

const SCRIPTS = [
  ["render-pptx.mjs", "skill/scripts/render-pptx.mjs", (n: string) => join(dir, `${n}.pptx`)],
  ["render-batch.mjs", "scripts/render-batch.mjs", (n: string) => join(dir, `${n}-svg`)],
] as const;

describe.each(SCRIPTS)("%s on an agenda past the chapter cap", (_name, script, out) => {
  it("says how many chapters were left out, once, and still draws the first 16", () => {
    const cfg = [0, 1].map((h) => ({ kind: "agenda", chapters: chapters(20), highlight: h }));
    const r = run([script, write("many.json", cfg), out("many")]);
    expect(r.status).toBe(0);
    expect(r.stderr.match(/an agenda holds at most 16 chapters; the last 4 of 20 are left out/g)).toHaveLength(1);
  });

  it("says is for the one chapter left out", () => {
    const r = run([script, write("one-over.json", { kind: "agenda", chapters: chapters(17) }), out("one-over")]);
    expect(r.stderr).toContain("the last chapter of 17 is left out");
  });

  it("refuses a slide that would highlight a chapter that was cut", () => {
    const cfg = [16, 15].map((h) => ({ kind: "agenda", chapters: chapters(20), highlight: h }));
    const r = run([script, write("past.json", cfg), out("past")]);
    expect(r.status).toBe(1);
    expect(r.stderr).toContain("chapter 17 is past the 16 an agenda holds, so this slide would highlight nothing");
  });

  it("refuses a highlight that is no chapter of the list, and accepts -1, null and none", () => {
    for (const highlight of [3, -2, 1.5, "one", true]) {
      const r = run([script, write("lost.json", { kind: "agenda", chapters: chapters(3), highlight }), out("lost")]);
      expect(r.status, `highlight ${JSON.stringify(highlight)}`).toBe(1);
      expect(r.stderr).toContain(
        "would highlight nothing — use a whole number from -1 (no chapter highlighted) to 2 (0 is the first chapter)",
      );
    }
    for (const highlight of [-1, 0, 2, "1", null, undefined]) {
      const r = run([script, write("fine.json", { kind: "agenda", chapters: chapters(3), highlight }), out("fine")]);
      expect(r.status, `highlight ${JSON.stringify(highlight)}`).toBe(0);
    }
  });

  it("says nothing at the cap", () => {
    const r = run([
      script,
      write("exact.json", { kind: "agenda", chapters: chapters(16), highlight: 15 }),
      out("exact"),
    ]);
    expect(r.status).toBe(0);
    expect(r.stderr).not.toContain("left out");
  });
});

describe.each(SCRIPTS)("%s command line", (_name, script, out) => {
  it("refuses a flag in the output place as an unknown argument, and writes nothing called that", () => {
    const input = write("flag.json", { kind: "agenda", chapters: chapters(3) });
    const r = run([script, input, "-o", out("flag")]);
    expect(r.status).toBe(2);
    expect(r.stderr).toContain("unknown argument: -o");
    expect(r.stderr).toContain("usage: node scripts/");
    expect(readdirSync(process.cwd())).not.toContain("-o");
  });

  it("prints the usage for --help after a file, and refuses an unknown flag before it", () => {
    const input = write("help.json", { kind: "agenda", chapters: chapters(3) });
    const h = run([script, input, "--help"]);
    expect(h.status).toBe(0);
    expect(h.stdout).toContain("usage: node scripts/");
    const u = run([script, "--nope", input]);
    expect(u.status).toBe(2);
    expect(u.stderr).toContain("unknown argument: --nope");
  });

  it("refuses a lone dash as an unknown argument and writes nothing called that", () => {
    const input = write("dash.json", { kind: "agenda", chapters: chapters(3) });
    const r = run([script, input, "-"]);
    expect(r.status).toBe(2);
    expect(r.stderr).toContain("unknown argument: -");
    expect(readdirSync(process.cwd())).not.toContain("-");
  });

  it("refuses a third argument instead of ignoring it", () => {
    const input = write("extra.json", { kind: "agenda", chapters: chapters(3) });
    const r = run([script, input, out("extra"), "stray"]);
    expect(r.status).toBe(2);
    expect(r.stderr).toContain("unexpected argument: stray");
  });
});

describe("render-pptx.mjs output that is the input", () => {
  it("refuses it and leaves the config as it was, also under another letter case on Windows", () => {
    const input = write("same.json", { kind: "agenda", chapters: chapters(3) });
    const before = readFileSync(input, "utf8");
    for (const out of [input, process.platform === "win32" ? input.toUpperCase() : input]) {
      const r = run(["skill/scripts/render-pptx.mjs", input, out]);
      expect(r.status).toBe(1);
      expect(r.stderr).toContain("the output is the input file");
    }
    expect(readFileSync(input, "utf8")).toBe(before);
  });
});
