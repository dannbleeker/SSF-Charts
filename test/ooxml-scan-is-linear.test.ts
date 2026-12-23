// @vitest-environment jsdom
/**
 * `topLevelElements` and `parseSlideSizeEmu` scan in linear time, and find exactly what their regexes found.
 *
 * Each rescanned to the end of the text from every `<` (or `<p:sldSz`) it failed at: 100 KB of `<b ` with no `>` took 5.3 s and
 * 360 KB of `<p:sldSz ` with no `>` took 29 s. Not reachable with a file PowerPoint accepts, and cheap to close. The old
 * regexes are kept here as the reference the new scans must agree with, on the slide XML pptxgenjs writes for every chart kind,
 * on the showcase deck's presentation.xml, and on a few tens of thousands of random small strings built from the characters
 * that matter (a raw `>` inside a quoted value, comments, CDATA, unterminated quotes). Growth is asserted as a ratio of work
 * on an input and the same input quadrupled, never as a wall-clock limit.
 */
import { readFileSync } from "node:fs";
import JSZip from "jszip";
import { describe, expect, it } from "vitest";
import { buildChart } from "../src/core/chart";
import { CHART_KINDS, sampleConfig } from "../src/core/samples";
import { parseSlideSizeEmu, topLevelElements } from "../src/render/ooxml";
import { buildDeckBase64 } from "../src/render/pptx-deck";

/** The implementation this replaced, verbatim, for comparison only. */
function oldTopLevelElements(xml: string): string[] {
  const out: string[] = [];
  let depth = 0;
  let start = -1;
  const tag = /<(\/?)([A-Za-z0-9:_-]+)((?:"[^"]*"|'[^']*'|[^>"'])*?)(\/?)>/g;
  let m: RegExpExecArray | null;
  while ((m = tag.exec(xml))) {
    const closing = m[1] === "/";
    const selfClosing = m[4] === "/";
    if (selfClosing) {
      if (depth === 0) out.push(m[0]);
      continue;
    }
    if (closing) {
      depth--;
      if (depth === 0 && start >= 0) {
        out.push(xml.slice(start, m.index + m[0].length));
        start = -1;
      }
      continue;
    }
    if (depth === 0) start = m.index;
    depth++;
  }
  return out;
}

function oldParseSlideSizeEmu(presentationXml: string): { cx: number; cy: number } | null {
  const tag = /<p:sldSz\b[^>]*\/?>/.exec(presentationXml);
  if (!tag) return null;
  const cx = /\scx="(\d+)"/.exec(tag[0]);
  const cy = /\scy="(\d+)"/.exec(tag[0]);
  if (!cx || !cy) return null;
  const w = Number(cx[1]);
  const h = Number(cy[1]);
  if (!(w >= 914400 && w <= 51206400) || !(h >= 914400 && h <= 51206400)) return null;
  return { cx: w, cy: h };
}

describe("the same output on real input", () => {
  it("every chart kind's pptxgenjs slide XML splits into the same elements", async () => {
    expect(CHART_KINDS.length).toBeGreaterThan(10);
    for (const { kind } of CHART_KINDS) {
      const cfg = sampleConfig(kind);
      const built = await buildDeckBase64([{ scene: buildChart(cfg), configJson: JSON.stringify(cfg) }]);
      const zip = await JSZip.loadAsync(built.base64, { base64: true });
      const slide = await zip.file("ppt/slides/slide1.xml")!.async("string");
      const inner = slide.slice(
        slide.indexOf("</p:grpSpPr>") + "</p:grpSpPr>".length,
        slide.lastIndexOf("</p:spTree>"),
      );
      const was = oldTopLevelElements(inner);
      expect(was.length, kind).toBeGreaterThan(0);
      expect(topLevelElements(inner), kind).toEqual(was);
      expect(topLevelElements(slide), kind).toEqual(oldTopLevelElements(slide));
    }
  }, 120000);

  it("the showcase deck's presentation.xml gives the same slide size", async () => {
    const zip = await JSZip.loadAsync(readFileSync("examples/showcase.pptx"));
    const xml = await zip.file("ppt/presentation.xml")!.async("string");
    const was = oldParseSlideSizeEmu(xml);
    expect(was).not.toBeNull();
    expect(parseSlideSizeEmu(xml)).toEqual(was);
  });

  it("a quoted raw '>', a comment and CDATA are handled as before", () => {
    const xml = `<p:sp a="x>y"><p:t b='>'/></p:sp><!-- <p:x> --><p:q/><![CDATA[ <p:y> ]]><p:r></p:r>`;
    expect(topLevelElements(xml)).toEqual(oldTopLevelElements(xml));
    expect(topLevelElements(xml)[0]).toBe(`<p:sp a="x>y"><p:t b='>'/></p:sp>`);
  });
});

describe("the same output on random small strings", () => {
  it("topLevelElements agrees with the regex it replaced", () => {
    const pieces = [
      "<",
      ">",
      "/",
      '"',
      "'",
      " ",
      "a",
      "b:c",
      "=",
      "!--",
      "-->",
      "<p:x",
      "</p:x>",
      "<a ",
      "/>",
      'x="',
      "]]>",
    ];
    let seed = 12345;
    const rnd = () => (seed = (seed * 1103515245 + 12345) & 0x7fffffff) / 0x7fffffff;
    for (let n = 0; n < 40000; n++) {
      let s = "";
      for (let k = Math.floor(rnd() * 14); k >= 0; k--) s += pieces[Math.floor(rnd() * pieces.length)];
      const got = topLevelElements(s);
      expect(got, JSON.stringify(s)).toEqual(oldTopLevelElements(s));
    }
  });

  it("parseSlideSizeEmu agrees with the regex it replaced", () => {
    const pieces = [
      "<p:sldSz",
      " ",
      ">",
      "/>",
      ' cx="9144000"',
      ' cy="6858000"',
      ' cx="5"',
      "x",
      "<",
      "-->",
      "<!--",
      "\n",
      "<p:sldSzx",
    ];
    let seed = 99;
    const rnd = () => (seed = (seed * 1103515245 + 12345) & 0x7fffffff) / 0x7fffffff;
    for (let n = 0; n < 40000; n++) {
      let s = "";
      for (let k = Math.floor(rnd() * 10); k >= 0; k--) s += pieces[Math.floor(rnd() * pieces.length)];
      expect(parseSlideSizeEmu(s), JSON.stringify(s)).toEqual(oldParseSlideSizeEmu(s));
    }
  });
});

/** Seconds per call: the best of a few samples, each long enough to be above timer noise. */
function perCall(fn: () => void): number {
  const t0 = performance.now();
  fn();
  const first = Math.max(performance.now() - t0, 0.02);
  const reps = Math.min(2000, Math.max(1, Math.ceil(30 / first)));
  let best = Infinity;
  for (let sample = 0; sample < 4; sample++) {
    const t = performance.now();
    for (let i = 0; i < reps; i++) fn();
    best = Math.min(best, (performance.now() - t) / reps);
  }
  return best;
}

describe("work grows about linearly when the hostile input quadruples", () => {
  // Quadrupled: linear work grows about 4x (a little more from allocation), quadratic about 16x; 9 sits between with room for load.
  const LIMIT = 9;
  const cases: [string, (n: number) => string, (s: string) => unknown][] = [
    ["topLevelElements: '<b ' with no '>'", (n) => "<b ".repeat(n), topLevelElements],
    ["topLevelElements: an unterminated quote after every tag", (n) => '<b "'.repeat(n), topLevelElements],
    ["topLevelElements: '<b x=\"' pairs that never close a tag", (n) => '<b x="1" '.repeat(n), topLevelElements],
    ["parseSlideSizeEmu: '<p:sldSz ' with no '>'", (n) => "<p:sldSz ".repeat(n), parseSlideSizeEmu],
  ];
  for (const [name, make, fn] of cases) {
    it(
      name,
      () => {
        // The ratio of the SAME work at two sizes, taken again when a busy machine skewed one side: a quadratic scan reads about 16 on every
        // try, so the best of a few only forgives a pause that landed on the small input (a 10x once, with the whole suite and a browser running).
        const n = 3000;
        let best = Infinity;
        let seen = "";
        for (let attempt = 0; attempt < 5 && best >= LIMIT; attempt++) {
          const small = perCall(() => fn(make(n)));
          const big = perCall(() => fn(make(4 * n)));
          if (big / small < best) {
            best = big / small;
            seen = `${small.toFixed(3)} ms -> ${big.toFixed(3)} ms`;
          }
        }
        expect(best, `${name}: ${seen}`).toBeLessThan(LIMIT);
      },
      120000,
    );
  }
});
