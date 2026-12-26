import { expect, it } from "vitest";
import { spawnSync } from "node:child_process";
import { mkdtempSync, readFileSync, writeFileSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";
import JSZip from "jszip";

/** Centred on the slide at its own size, a chart larger than the slide hung over both edges, and nothing said so. */
it("render-pptx fits a chart larger than the slide to it, keeps its proportions, and says so", async () => {
  const dir = mkdtempSync(join(tmpdir(), "pc-large-"));
  const chart = (size: object) => ({
    kind: "clustered",
    ...size,
    data: { categories: ["a", "b"], series: [{ name: "s", values: [1, 2] }] },
  });
  const configs = [
    chart({ width: 1200, height: 700 }),
    chart({ width: 960, height: 540 }),
    chart({ height: 800 }),
    { kind: "agenda", chapters: ["a", "b"], width: 2000 },
  ];
  writeFileSync(join(dir, "in.json"), JSON.stringify(configs));
  const r = spawnSync(
    process.execPath,
    ["skill/scripts/render-pptx.mjs", join(dir, "in.json"), join(dir, "out.pptx")],
    {
      encoding: "utf8",
    },
  );
  expect(r.status, r.stderr).toBe(0);
  expect(r.stderr).toContain(
    "chart 1: note: larger than the slide, which is 960 x 540 pt, so it is drawn at 926 x 540",
  );
  expect(r.stderr).not.toContain("chart 2: note");
  expect(r.stderr).toContain("chart 3: note: larger than the slide");
  expect(r.stderr).toContain(
    "chart 4: note: larger than the slide, which is 960 x 540 pt, so it is drawn at 960 x 540",
  );
  const zip = await JSZip.loadAsync(readFileSync(join(dir, "out.pptx")));
  for (const n of [1, 2, 3]) {
    const xml = await zip.file(`ppt/slides/slide${n}.xml`)!.async("string");
    const frame = /<p:grpSpPr><a:xfrm[^>]*><a:off x="(-?\d+)" y="(-?\d+)"\/><a:ext cx="(\d+)" cy="(\d+)"/.exec(
      xml.slice(xml.indexOf("PowerChart")),
    );
    expect(frame, `slide ${n}`).toBeTruthy();
    const [x, y, w, h] = frame!.slice(1).map((v) => Number(v) / 12700);
    expect(x).toBeGreaterThan(-1);
    expect(y).toBeGreaterThan(-1);
    expect(x + w).toBeLessThan(961);
    expect(y + h).toBeLessThan(541);
  }
}, 60_000);
