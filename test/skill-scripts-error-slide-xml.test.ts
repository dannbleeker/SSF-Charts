import { beforeAll, describe, expect, it } from "vitest";
import { spawnSync } from "node:child_process";
import { existsSync, mkdtempSync, readFileSync, writeFileSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";
import JSZip from "jszip";

/**
 * skill/scripts/render-pptx.mjs: the error slide wrote its message without the script's own XML cleaning, so a control
 * character in a user's own text (a kind the message quotes) gave a .pptx PowerPoint offers to repair. Every part of a
 * deck holding one failed chart, one chart with control characters in all its texts, a picture chart and an agenda is
 * free of them.
 */

const LIB = "dist-lib/ssf-charts.js";
beforeAll(() => {
  if (existsSync(LIB) && readFileSync(LIB, "utf8").includes("parseDateToken")) return;
  const r = spawnSync(process.execPath, ["node_modules/vite/bin/vite.js", "build", "--config", "vite.config.lib.ts"], {
    encoding: "utf8",
  });
  if (r.status !== 0) throw new Error(`build:lib failed: ${r.stderr}`);
}, 180_000);

describe("render-pptx.mjs error slide and text sinks", () => {
  it("writes no control character into any part of the deck", async () => {
    const dir = mkdtempSync(join(tmpdir(), "pc-xml-"));
    const data = { categories: ["C\u0003"], series: [{ name: "S\u0004", values: [1] }] };
    const configs = [
      { kind: "a\u0001b\u000bc", data },
      { kind: "clustered", title: "T\u0001\u000bx", footnote: "F\u0002", data },
      { kind: "clustered", render: "image", title: "T\u0001", data },
      { kind: "agenda", title: "A\u0001", chapters: ["x\u0005"] },
    ];
    const input = join(dir, "c.json");
    writeFileSync(input, JSON.stringify(configs));
    const output = join(dir, "o.pptx");
    const r = spawnSync(process.execPath, ["skill/scripts/render-pptx.mjs", input, output], { encoding: "utf8" });
    expect(r.status).toBe(1);
    const zip = await JSZip.loadAsync(readFileSync(output));
    const bad: string[] = [];
    for (const [name, file] of Object.entries(zip.files)) {
      if (file.dir || !/\.(xml|rels)$/.test(name)) continue;
      // eslint-disable-next-line no-control-regex -- the control characters are the point
      if (/[\u0000-\u0008\u000B\u000C\u000E-\u001F]/.test(await file.async("string"))) bad.push(name);
    }
    expect(bad).toEqual([]);
  });
});
