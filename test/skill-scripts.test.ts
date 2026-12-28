import { beforeAll, describe, expect, it } from "vitest";
import { spawnSync } from "node:child_process";
import { copyFileSync, existsSync, mkdirSync, mkdtempSync, readdirSync, readFileSync, writeFileSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";
import JSZip from "jszip";

/**
 * The two shipped batch renderers are plain scripts, so they are driven here as
 * subprocesses: scripts/render-batch.mjs (copied into the skill package as
 * scripts/render-svg.mjs) and skill/scripts/render-pptx.mjs. skill.test.ts
 * covers the pptx geometry; this file covers the batch and colour behaviour
 * that used to silently lose whole charts.
 *
 * (JSZip reads the .pptx — it ships with pptxgenjs, which writes it.)
 */

const LIB = "dist-lib/ssf-charts.js";

function ensureLib() {
  if (existsSync(LIB)) return;
  // Run vite's entry directly rather than the node_modules/.bin shim, which is
  // not executable on every dev box (Windows AppLocker).
  const r = spawnSync(process.execPath, ["node_modules/vite/bin/vite.js", "build", "--config", "vite.config.lib.ts"], {
    encoding: "utf8",
  });
  if (r.status !== 0) throw new Error(`build:lib failed: ${r.stderr}`);
}

const run = (args: string[]) => spawnSync(process.execPath, args, { encoding: "utf8" });

const write = (dir: string, name: string, cfgs: unknown) => {
  const file = join(dir, name);
  writeFileSync(file, JSON.stringify(cfgs));
  return file;
};

describe("render-batch.mjs — the skill's SVG previewer", () => {
  const dir = mkdtempSync(join(tmpdir(), "pc-batch-"));
  beforeAll(ensureLib, 180000);

  it("renders an agenda config instead of aborting the whole batch", () => {
    // kind:"agenda" is a documented config (SKILL.md), but buildChart has no such
    // kind: routing it there threw at config #1 and left the out/ directory EMPTY,
    // silently losing the waterfall and pie previews of the same run.
    const out = join(dir, "agenda-out");
    const input = write(dir, "agenda.json", [
      { kind: "agenda", chapters: ["Context", "Findings", "Recommendation"], highlight: 0 },
      {
        kind: "waterfall",
        title: "EBITDA",
        data: { categories: ["A", "B", "C"], series: [{ name: "D", values: [50, 20, 0] }] },
        waterfall: { totalIndices: [2] },
      },
      { kind: "pie", title: "Share", data: { categories: ["A", "B"], series: [{ name: "S", values: [75, 25] }] } },
    ]);
    const r = run(["scripts/render-batch.mjs", input, out]);
    expect(r.status).toBe(0);
    expect(readdirSync(out).sort()).toEqual(["01-agenda.svg", "02-ebitda.svg", "03-share.svg"]);
    // The agenda SVG is the real chapter list, not an empty frame.
    expect(readFileSync(join(out, "01-agenda.svg"), "utf8")).toContain("Recommendation");
  });

  it("isolates a bad config so the rest of the batch still renders", () => {
    const out = join(dir, "bad-out");
    const input = write(dir, "bad.json", [
      { kind: "pie" }, // no data — throws inside buildChart
      { kind: "pie", title: "Share", data: { categories: ["A"], series: [{ name: "S", values: [1] }] } },
    ]);
    const r = run(["scripts/render-batch.mjs", input, out]);
    expect(readdirSync(out)).toEqual(["02-share.svg"]); // the good one survives
    expect(r.stderr).toContain("chart 1:");
    expect(r.status).toBe(1); // …and the failure is still reported
  });

  it("names itself from argv, so the packaged copy prints its own filename", () => {
    // build-skill.mjs copies this script in as scripts/render-svg.mjs; a usage
    // line hardcoding "render-batch.mjs" pointed the skill's user at a file that
    // does not exist in the zip. Reproduce the packaged layout in a temp dir.
    const pkg = mkdtempSync(join(tmpdir(), "pc-pkg-"));
    mkdirSync(join(pkg, "scripts"));
    mkdirSync(join(pkg, "dist-lib"));
    copyFileSync("scripts/render-batch.mjs", join(pkg, "scripts", "render-svg.mjs"));
    copyFileSync(LIB, join(pkg, "dist-lib", "ssf-charts.js"));
    const r = run([join(pkg, "scripts", "render-svg.mjs")]);
    expect(r.status).toBe(2);
    expect(r.stderr).toContain("usage: node scripts/render-svg.mjs");
    expect(r.stderr).not.toContain("render-batch.mjs");
  });
});

describe("render-pptx.mjs — paints", () => {
  const dir = mkdtempSync(join(tmpdir(), "pc-paint-"));
  const out = join(dir, "paints.pptx");
  const slides: string[] = [];

  beforeAll(async () => {
    ensureLib();
    const input = write(dir, "paints.json", [
      {
        kind: "clustered",
        data: {
          categories: ["Q1", "Q2"],
          series: [
            { name: "Alpha", values: [10, 20], color: "red" },
            { name: "Beta", values: [5, 8], color: "steelblue" },
          ],
        },
      },
      {
        kind: "clustered",
        data: { categories: ["Q1"], series: [{ name: "A", values: [10], color: "rgba(100, 150, 200, 50%)" }] },
      },
      {
        kind: "clustered",
        title: "Dark deck chart",
        style: { background: "#1a1a1a", text: "#ffffff", mutedText: "#cccccc", axis: "#888888" },
        data: { categories: ["Q1", "Q2"], series: [{ name: "Sales", values: [10, 20] }] },
      },
      {
        kind: "mekko",
        data: {
          categories: ["Q1", "Q2"],
          series: [
            { name: "Base", values: [10, 12], color: "transparent" },
            { name: "Range", values: [20, 18] },
          ],
        },
      },
    ]);
    const r = run(["skill/scripts/render-pptx.mjs", input, out]);
    if (r.status !== 0) throw new Error(`render-pptx failed: ${r.stderr}`);
    const zip = await JSZip.loadAsync(readFileSync(out));
    for (let i = 1; i <= 4; i++) slides.push(await zip.file(`ppt/slides/slide${i}.xml`)!.async("string"));
  }, 180000);

  it("resolves named CSS colours instead of collapsing them to one grey", () => {
    // Both series used to render 808080, so the deck could no longer tell Alpha
    // from Beta — the SVG and Office.js renderers both keep the two hues.
    expect(slides[0]).toContain('val="FF0000"'); // red
    expect(slides[0]).toContain('val="4682B4"'); // steelblue
    expect(slides[0]).not.toContain('val="808080"');
  });

  it("reads a percentage alpha without scaling the RGB channels to white", () => {
    // `/%/` over the whole argument list treated the 50% ALPHA as a percent
    // colour and multiplied every channel by 2.55 → FFFFFF.
    expect(slides[1]).toContain('val="6496C8"');
    expect(slides[1]).toMatch(/<a:srgbClr val="6496C8"><a:alpha val="50000"\/>/);
  });

  it("gives the slide the chart's own background, so dark ink stays readable", () => {
    expect(slides[2]).toContain('<p:bg><p:bgPr><a:solidFill><a:srgbClr val="1A1A1A"/>');
    expect(slides[0]).toContain('<p:bg><p:bgPr><a:solidFill><a:srgbClr val="FFFFFF"/>'); // default unchanged
  });

  it("draws a transparent series as nothing, not as a solid block", () => {
    // color:"transparent" is the documented floating-segment idiom; it has no
    // hex, and painting it as a named colour put opaque blocks on the slide.
    expect(slides[3]).not.toContain('val="808080"');
    expect(slides[3]).not.toContain('val="000000"');
  });
});

describe('render-pptx.mjs — render:"image" mode', () => {
  const dir = mkdtempSync(join(tmpdir(), "pc-image-"));
  const out = join(dir, "image.pptx");
  let zip: JSZip;

  beforeAll(async () => {
    ensureLib();
    // A native-shapes chart AND an image-mode chart in the same batch, so we
    // can prove image-mode collapses to one <p:pic> while a sibling
    // shapes-mode chart in the same run still emits its 20+ <p:sp> elements.
    const input = write(dir, "image.json", [
      {
        kind: "stacked",
        data: { categories: ["Q1", "Q2"], series: [{ name: "A", values: [10, 20] }] },
      },
      {
        kind: "violin",
        render: "image",
        data: { categories: ["North", "South"], series: [{ name: "sample", values: [1, 2] }] },
      },
      // A category holding U+000B, the Shift+Enter line break Word and
      // PowerPoint write, which XML 1.0 forbids. See the descr test below.
      {
        kind: "violin",
        render: "image",
        data: { categories: ["North\u000bregion", "South"], series: [{ name: "sample", values: [1, 2] }] },
      },
    ]);
    const r = run(["skill/scripts/render-pptx.mjs", input, out]);
    if (r.status !== 0) throw new Error(`render-pptx failed: ${r.stderr}`);
    zip = await JSZip.loadAsync(readFileSync(out));
  }, 180000);

  it("collapses an image-mode chart to a single <p:pic> — no chart shapes", async () => {
    // The escape hatch: a whole scene as one picture object, so a dense chart
    // stays under the PowerPoint-web shape wall (office-js #4272 / #5022 /
    // #6498). Violin at native shapes is ~250 <p:sp>; at render:"image", zero.
    const slide2 = await zip.file("ppt/slides/slide2.xml")!.async("string");
    expect(slide2).toContain("<p:pic>");
    expect(slide2).not.toContain("<p:sp>");
  });

  it("writes the picture's alt text without characters XML forbids", async () => {
    // pptxgenjs escapes & < > " ' in altText and nothing else, and every other
    // text sink runs xmlText first. This one wrote a category's U+000B raw into
    // descr: slide3.xml was not well-formed, PowerPoint offered to repair the
    // deck, and the CLI reported success.
    const slide3 = await zip.file("ppt/slides/slide3.xml")!.async("string");
    expect(slide3, "the line break became nothing, not a space").toMatch(/descr="[^"]*North region/);
    // eslint-disable-next-line no-control-regex
    expect(slide3).not.toMatch(/[\u0000-\u0008\u000b\u000c\u000e-\u001f]/);
  });

  it("names the picture PowerChart, like every other chart object", async () => {
    // Not cosmetic. Every repair path in src/render/ finds a chart by
    // `name === "PowerChart"` — retagSlideChart, rescueGroupAndTag,
    // slideHoldsOnlyChart — so a picture left with pptxgenjs's default
    // "Image 0" carries its config tag and is invisible to all of them. The
    // Office.js picture path has always named its shape this way; the
    // generated deck did not, so the two renderers disagreed on the one string
    // that machinery keys on, and the committed showcase deck shipped a chart
    // that could never be repaired.
    const slide2 = await zip.file("ppt/slides/slide2.xml")!.async("string");
    const names = [...slide2.matchAll(/<p:cNvPr[^>]*name="([^"]*)"/g)].map((m) => m[1]);
    expect(names, `picture is named ${JSON.stringify(names)}`).toContain("PowerChart");
  });

  it("keeps shapes mode intact when another item in the same batch went image", async () => {
    // Cross-contamination check: the image-mode branch is opt-in per config;
    // a sibling shapes-mode chart must not accidentally get rasterised.
    const slide1 = await zip.file("ppt/slides/slide1.xml")!.async("string");
    expect(slide1).not.toContain("<p:pic>");
    expect((slide1.match(/<p:sp>/g) ?? []).length).toBeGreaterThan(5);
  });

  it("embeds the picture as a real media part, not a broken relationship", async () => {
    // pptxgenjs writes the PNG under ppt/media/ and links it via slide rels;
    // if the base64 wire-through failed the relationship would dangle.
    const rels = await zip.file("ppt/slides/_rels/slide2.xml.rels")!.async("string");
    expect(rels).toMatch(/Target="[^"]+\.png"/);
    const media = zip.file(/ppt\/media\/image.*\.png/);
    expect(media.length).toBeGreaterThan(0);
    const pngBuf = await media[0].async("uint8array");
    // Real PNG magic bytes: 89 50 4E 47 0D 0A 1A 0A. Guards against a
    // "raster silently returned empty" regression.
    expect(pngBuf[0]).toBe(0x89);
    expect(pngBuf[1]).toBe(0x50);
    expect(pngBuf[2]).toBe(0x4e);
    expect(pngBuf[3]).toBe(0x47);
    expect(pngBuf.length).toBeGreaterThan(500);
  });
});

describe("render-pptx.mjs — exotic node kinds and error isolation", () => {
  const dir = mkdtempSync(join(tmpdir(), "pc-exotic-"));
  const out = join(dir, "exotic.pptx");
  const slides: string[] = [];
  let status: number | null = null;
  let stderr = "";

  beforeAll(async () => {
    ensureLib();
    // Kinds the other pptx suites never route through this renderer, so the
    // ellipse / symbol / polygon / chevron / arrowhead arms of addNode were
    // painted only by the live Office.js path and this headless one silently.
    // The bad config in the middle exercises the per-config try/catch: it must
    // stamp an error slide and carry on, not abort the surviving four.
    const input = write(dir, "exotic.json", [
      {
        kind: "scatter", // markers → ellipse / symbol nodes
        data: {
          categories: ["a", "b", "c"],
          series: [
            { name: "X", values: [1, 2, 3] },
            { name: "Y", values: [10, 30, 20], marker: "circle" },
          ],
        },
      },
      {
        kind: "radar", // closed series ring → polygon node
        data: { categories: ["N", "E", "S", "W"], series: [{ name: "R", values: [3, 5, 2, 4] }] },
      },
      {
        kind: "gantt", // bars + dependency arrows → chevron / arrowhead nodes
        // Start / End rows: a gantt with neither is refused as a framed empty chart (see skill-scripts-unreadable-values)
        data: {
          categories: ["Design", "Build"],
          series: [
            { name: "Start", values: [0, 2] },
            { name: "End", values: [2, 5] },
          ],
        },
      },
      { kind: "pie" }, // no data → throws inside buildChart → error slide
      {
        kind: "clustered", // a plain survivor after the failure
        data: { categories: ["Q1"], series: [{ name: "S", values: [10] }] },
      },
    ]);
    const r = run(["skill/scripts/render-pptx.mjs", input, out]);
    status = r.status;
    stderr = r.stderr;
    const zip = await JSZip.loadAsync(readFileSync(out));
    for (let i = 1; i <= 5; i++) slides.push(await zip.file(`ppt/slides/slide${i}.xml`)!.async("string"));
  }, 180000);

  it("isolates the failing chart to an error slide and reports a non-zero exit", () => {
    expect(status).toBe(1);
    expect(stderr).toContain("chart 4:");
    // Slide 4 is the stamped error slide; the surrounding four are real charts.
    expect(slides[3]).toContain("failed:");
    expect(slides.filter((s) => s.includes("failed:"))).toHaveLength(1);
  });

  it("still renders every chart around the failure, including custom geometry", () => {
    // The exotic kinds land as native shapes (custGeom for the closed polygon /
    // sector arcs), not as pictures — the whole point of the renderer.
    expect(slides).toHaveLength(5);
    const painted = slides.filter((s) => !s.includes("failed:") && (s.includes("custGeom") || s.includes("<p:sp>")));
    expect(painted).toHaveLength(4);
    expect(
      slides.some((s) => s.includes("custGeom")),
      "no custom geometry anywhere",
    ).toBe(true);
    // The plain survivor after the error slide really rendered.
    expect(slides[4]).toContain("<p:sp>");
  });
});
