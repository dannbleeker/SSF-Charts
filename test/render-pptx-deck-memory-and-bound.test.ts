import { beforeAll, describe, expect, it } from "vitest";
import { spawnSync } from "node:child_process";
import { existsSync, mkdtempSync, readFileSync, writeFileSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";
import JSZip from "jszip";
import pptxgen from "pptxgenjs";
import { MAX_DECK_SHAPES, SLIDE_SHAPES, deckRefusal } from "../skill/scripts/pptx-paint.mjs";
import { buildChart } from "../src/core/chart";
import { injectGroupsAndTags, injectGroupsAndTagsToBytes } from "../src/render/ooxml";

/**
 * 300 charts of 40 categories x 12 series ran the headless deck writer out of memory at 1 GB, with a raw V8 dump
 * and no word of what to change. Two causes. The deck was written, read back and written again as BASE64, which
 * JSZip builds a character at a time: about 4.4 MB of heap for each chart, against about 1.1 MB as bytes. And
 * nothing said a deck can be too big. Counted in heap and in shapes, never in seconds: the child runs under a heap
 * limit that the old writer cannot stay under.
 */

const LIB = "dist-lib/ssf-charts.js";
beforeAll(() => {
  if (existsSync(LIB)) return;
  const r = spawnSync(process.execPath, ["node_modules/vite/bin/vite.js", "build", "--config", "vite.config.lib.ts"], {
    encoding: "utf8",
  });
  if (r.status !== 0) throw new Error(`build:lib failed: ${r.stderr}`);
}, 180_000);

const chart = (k: number) => ({
  kind: "clustered",
  title: `Chart ${k}`,
  data: {
    categories: Array.from({ length: 40 }, (_, i) => `Cat ${i}`),
    series: Array.from({ length: 12 }, (_, s) => ({
      name: `Series ${s}`,
      values: Array.from({ length: 40 }, (_, i) => 10 + ((i * 7 + s * 13 + k) % 50)),
    })),
  },
});

const dir = mkdtempSync(join(tmpdir(), "pc-deck-bound-"));
const writeJson = (name: string, value: unknown) => {
  const file = join(dir, name);
  writeFileSync(file, JSON.stringify(value));
  return file;
};
// A child that has not finished in 100 s is stopped, so a writer with no bound fails on its exit status instead of hanging the run.
const render = (input: string, out: string, nodeArgs: string[] = []) =>
  spawnSync(process.execPath, [...nodeArgs, "skill/scripts/render-pptx.mjs", input, out], {
    encoding: "utf8",
    timeout: 100_000,
  });

describe("a deck of many charts is written within a small heap", () => {
  it("30 charts of 40 x 12 go through under an 80 MB heap, and every one is tagged", () => {
    const input = writeJson(
      "thirty.json",
      Array.from({ length: 30 }, (_, k) => chart(k)),
    );
    const out = join(dir, "thirty.pptx");
    // The base64 route needed about 130 MB for these; as bytes they need about 35.
    const r = render(input, out, ["--max-old-space-size=80"]);
    expect(r.stderr, "no V8 dump").not.toMatch(/heap out of memory|FATAL ERROR/);
    expect(r.status, r.stderr).toBe(0);
    expect(r.stdout).toContain("30 slides, all as native shapes");
    return JSZip.loadAsync(readFileSync(out)).then(async (zip) => {
      const slides = Object.keys(zip.files).filter((f) => /^ppt\/slides\/slide\d+\.xml$/.test(f));
      expect(slides).toHaveLength(30);
      const tags = Object.keys(zip.files).filter((f) => /^ppt\/tags\/tag\d+\.xml$/.test(f));
      expect(tags).toHaveLength(30);
      const one = await zip.file(tags[0])!.async("string");
      expect(one).toContain("POWERCHART_CONFIG");
    });
  }, 150_000);

  it("dresses a deck the same whether it is read as base64 or as bytes", async () => {
    expect(typeof injectGroupsAndTagsToBytes).toBe("function");
    const pres = new pptxgen();
    for (let i = 0; i < 4; i++) {
      const slide = pres.addSlide();
      slide.addText(`one ${i}`, { x: 1, y: 1, w: 3, h: 1 });
      slide.addText(`two ${i}`, { x: 1, y: 3, w: 3, h: 1 });
    }
    const bytes = (await pres.write({ outputType: "uint8array" })) as Uint8Array;
    const base64 = Buffer.from(bytes).toString("base64");
    const dressing = [
      { configJson: JSON.stringify(chart(1)), title: "A", origin: [10, 20] as [number, number] },
      { group: false },
      { configJson: JSON.stringify(chart(2)), title: "B", desc: "alt <text>", origin: [0, 0] as [number, number] },
      { configJson: JSON.stringify(chart(3)), slot: 2, title: "C" },
    ];
    const viaBase64 = await injectGroupsAndTags(base64, dressing);
    const viaBytes = await injectGroupsAndTagsToBytes(bytes, dressing);
    expect(viaBytes.shapesPerSlide).toEqual(viaBase64.shapesPerSlide);
    const a = await JSZip.loadAsync(viaBase64.base64, { base64: true });
    const b = await JSZip.loadAsync(viaBytes.bytes);
    expect(Object.keys(b.files).sort()).toEqual(Object.keys(a.files).sort());
    for (const name of Object.keys(a.files)) {
      if (a.files[name].dir) continue;
      expect(await b.file(name)!.async("string"), name).toBe(await a.file(name)!.async("string"));
    }
  });
});

describe("a deck that is too big for one process says so", () => {
  it("never refuses the first chart, however big", () => {
    expect(deckRefusal(5, 0, 0, MAX_DECK_SHAPES * 10)).toBeNull();
  });

  it("refuses by what the charts already weigh, at the line and not before", () => {
    // Two slides by then (the one held and the one asked for), each counted at SLIDE_SHAPES beside its shapes: the line
    // is the same one, moved by the slides' share.
    const room = MAX_DECK_SHAPES - 100 - 2 * SLIDE_SHAPES;
    expect(deckRefusal(2, 1, 100, room)).toBeNull();
    expect(deckRefusal(2, 1, 100, room + 1)).not.toBeNull();
  });

  it("names how many charts were asked for, where it stopped, and what to do", () => {
    const why = deckRefusal(1200, 600, 320_400, 534)!;
    expect(why).toContain("1,200 charts");
    expect(why).toContain("charts 1 to 600");
    expect(why).toContain("chart 601");
    expect(why).toMatch(/Split the file/);
    // 300,000 at 550 a chart (534 shapes and a slide's 16): about 545 charts a deck.
    expect(why).toContain("about 545 charts");
    expect(why, "it says how a slide is counted").toContain(`each slide counts as ${SLIDE_SHAPES} more`);
  });

  it("lets every deck that works today through: the showcase, 100 and 300 charts of 40 x 12", () => {
    const refusedAt = (count: number, each: number) => {
      for (let i = 0; i < count; i++) if (deckRefusal(count, i, i * each, each)) return i;
      return -1;
    };
    expect(refusedAt(123, 46)).toBe(-1); // the shipped showcase is 123 charts, about 5,600 shapes
    expect(refusedAt(100, 534)).toBe(-1);
    expect(refusedAt(300, 534)).toBe(-1);
    expect(refusedAt(600, 534)).toBe(545); // 545 charts fit (299,750 with their slides); the 546th, at index 545, would not
  });

  it("stops a chart of 4,096 categories x 40 series among others with its own message, before it runs out of memory", () => {
    // A small chart, then one of 4,096 categories x 40 series (about 328,000 shapes), then a small one. This was refused as
    // "this file asks for 3 charts ... chart 2 would add" by the DECK's line, with no file at all. The chart is over the line
    // of ONE chart (`MAX_CHART_SHAPES`) on its own, so it is now refused by that, in its own words, and the two small charts
    // are drawn (see test/render-pptx-one-chart-too-big.test.ts).
    const heavy = {
      kind: "area",
      data: {
        categories: Array.from({ length: 4096 }, (_, i) => `c${i}`),
        series: Array.from({ length: 40 }, (_, s) => ({
          name: `s${s}`,
          values: Array.from({ length: 4096 }, (_, i) => 1 + ((i * 7 + s * 3) % 20)),
        })),
      },
    };
    const input = writeJson("heavy.json", [chart(1), heavy, chart(3)]);
    const out = join(dir, "heavy.pptx");
    const r = render(input, out);
    expect(r.status).toBe(1);
    expect(r.stderr).toContain("chart 2: this one chart is too big");
    expect(r.stderr).toContain("chart 2 of 3");
    expect(r.stderr).not.toMatch(/heap out of memory|at .*\.mjs:\d+/);
    expect(existsSync(out)).toBe(true);
  }, 150_000);
});

describe("a deck is also bounded by its slides, not only by the shapes on them", () => {
  // What a chart of three bars is in this engine, so the numbers below are the real ones and not a guess.
  const three = {
    kind: "clustered",
    data: { categories: ["a", "b", "c"], series: [{ name: "S", values: [1, 2, 3] }] },
  };
  const tiny = buildChart(three as never).nodes.length;
  const refusedAt = (count: number, each: number) => {
    for (let i = 0; i < count; i++) if (deckRefusal(count, i, i * each, each)) return i;
    return -1;
  };

  it("a chart of three bars is the few shapes the finding said", () => {
    expect(tiny).toBe(11);
  });

  it("refuses 20,000 charts of three bars (220,000 shapes): they ended in a heap dump under 1 GB", () => {
    // Counted by shapes alone this was -1, the whole file went through to the writer and the writer died.
    expect(refusedAt(20_000, tiny)).toBeGreaterThan(0);
    expect(refusedAt(20_000, tiny)).toBeLessThan(20_000);
  });

  it("refuses 60,000 charts with nothing to draw: no shapes at all, and still a deck of 60,000 slides", () => {
    expect(refusedAt(60_000, 0)).toBeGreaterThan(0);
    expect(refusedAt(60_000, 0)).toBeLessThan(60_000);
  });

  it("still lets 8,000 small charts through, as it always did", () => {
    expect(refusedAt(8_000, tiny)).toBe(-1);
  });

  it("a slide with no shapes on it still counts", () => {
    expect(SLIDE_SHAPES).toBeGreaterThan(0);
    // The first chart is still never refused; the second is, once the first holds the whole deck.
    expect(deckRefusal(2, 1, MAX_DECK_SHAPES - SLIDE_SHAPES, 0)).not.toBeNull();
    expect(deckRefusal(2, 1, MAX_DECK_SHAPES - 2 * SLIDE_SHAPES, 0)).toBeNull();
  });

  it("stops the writer on 60,000 empty charts with the message, no file and a plain exit, under a 1 GB heap", () => {
    const empty = { kind: "pie", data: { categories: [], series: [] } };
    const input = writeJson(
      "empty.json",
      Array.from({ length: 60_000 }, () => empty),
    );
    const out = join(dir, "empty.pptx");
    const r = render(input, out, ["--max-old-space-size=1024"]);
    expect(r.stderr, "no V8 dump").not.toMatch(/heap out of memory|FATAL ERROR/);
    expect(r.status).toBe(1);
    expect(r.stderr).toContain("this file asks for 60,000 charts");
    expect(r.stderr).toContain("Split the file");
    expect(existsSync(out)).toBe(false);
  }, 150_000);

  it("stops the writer on 20,000 charts of three bars with the message, no file and a plain exit, under a 1 GB heap", () => {
    const input = writeJson(
      "tiny.json",
      Array.from({ length: 20_000 }, () => three),
    );
    const out = join(dir, "tiny.pptx");
    const r = render(input, out, ["--max-old-space-size=1024"]);
    expect(r.stderr, "no V8 dump").not.toMatch(/heap out of memory|FATAL ERROR/);
    expect(r.status).toBe(1);
    expect(r.stderr).toContain("this file asks for 20,000 charts");
    expect(existsSync(out)).toBe(false);
  }, 150_000);
});

describe("the showcase deck is the one it was", () => {
  it("every part of the writer's output equals the committed showcase, bar the document's own date", async () => {
    const out = join(dir, "showcase.pptx");
    const r = render("examples/showcase.json", out);
    expect(r.status, r.stderr).toBe(0);
    expect(r.stdout).toContain("123 slides: 122 as native shapes, 1 as a picture");
    const made = await JSZip.loadAsync(readFileSync(out));
    const kept = await JSZip.loadAsync(readFileSync("examples/showcase.pptx"));
    expect(Object.keys(made.files).sort()).toEqual(Object.keys(kept.files).sort());
    const differing: string[] = [];
    for (const name of Object.keys(kept.files)) {
      // A picture is drawn with the machine's own fonts, so its bytes are not the same everywhere (CI's showcase check
      // leaves them out for the same reason); that it is there was asked above.
      if (kept.files[name].dir || name.startsWith("ppt/media/")) continue;
      const a = await made.file(name)!.async("uint8array");
      const b = await kept.file(name)!.async("uint8array");
      if (Buffer.compare(Buffer.from(a), Buffer.from(b)) !== 0) differing.push(name);
    }
    expect(differing).toEqual(["docProps/core.xml"]);
  }, 150_000);
});
