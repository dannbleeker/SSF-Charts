import { afterEach, describe, expect, it } from "vitest";
import { buildChart } from "../src/core/chart";
import { sampleConfig } from "../src/core/samples";
import { ellipsize, textWidth } from "../src/core/scene";
import type { ChartConfig } from "../src/core/types";

/**
 * A 400-DIGIT LABEL IS NOT WALKED CHARACTER BY CHARACTER, FIVE TIMES OVER.
 *
 * `textWidth` and `ellipsize` ask four questions of every code point (a line break? a surrogate? a combining mark?
 * full-width?), and a +-1e300 value with segment labels is a 400-character label measured about five times and
 * then cut one character at a time: a line chart of 4096 x 8 spent 64 million of those questions (2.3 s, and 12 s
 * on a busy machine, against 0.4 s for ordinary values). Text of printable ASCII and Latin letters has only one
 * answer, and takes it from a pattern test now. The widths and the cut it gives are the ones the walk gave.
 */
const PLAIN = [
  "Revenue 2025 (EUR m) — Nordic region incl. Åland",
  "1,000,000,000,000,000,000,000,000,000,000,000",
  "x".repeat(400),
];

describe("textWidth of text with one answer", () => {
  for (const fs of [7, 10.5, 13.37, 40])
    for (const bold of [false, true])
      it(`is the walk's number to the last bit at ${fs}pt${bold ? " bold" : ""}`, () => {
        for (const base of PLAIN)
          for (const len of [17, 18, 33, 100, base.length]) {
            const s = base.slice(0, len).replace(/—/g, "-");
            // A combining acute draws on its base and adds no width, but it takes the text off the one-answer
            // path: the walk is the reference for the same number.
            expect(Object.is(textWidth(s, fs, bold), textWidth(s + "́", fs, bold)), `${len} chars`).toBe(true);
          }
      });
});

describe("ellipsize of text with one answer", () => {
  it("cuts where a character-by-character walk cuts", () => {
    const s = "Quarterly revenue by region and channel, restated";
    for (const fs of [8, 11, 14.5])
      for (const bold of [false, true])
        for (let maxW = 5; maxW < textWidth(s, fs, bold) + 5; maxW += 3.7) {
          const unit = fs * (bold ? 0.58 : 0.54);
          let w = textWidth(s + "\u0301", fs, bold);
          const ell = textWidth("…", fs, bold);
          let end = s.length;
          const fits = w <= maxW;
          while (!fits && end > 0 && w + ell > maxW) {
            w -= unit;
            end--;
          }
          const cut = s.slice(0, end).trimEnd();
          const expected = fits ? s : cut ? `${cut}…` : "";
          expect(ellipsize(s, fs, bold, maxW), `${fs}pt bold=${bold} room ${maxW}`).toBe(expected);
        }
  });
});

describe("a line chart of +-1e300 values with segment labels", () => {
  const charCodeAt = String.prototype.charCodeAt;
  afterEach(() => {
    String.prototype.charCodeAt = charCodeAt;
  });

  it("reads each long label's characters a handful of times, not hundreds", () => {
    const C = 300;
    const S = 2;
    const base = sampleConfig("line");
    const cfg = {
      ...base,
      decorations: { ...base.decorations, segmentLabels: true },
      data: {
        categories: Array.from({ length: C }, (_, i) => "c" + i),
        series: Array.from({ length: S }, (_, k) => ({
          name: "s" + k,
          values: Array.from({ length: C }, (_, i) => ((i + k) % 2 ? 1e300 : -1e300)),
        })),
      },
    } as ChartConfig;
    let reads = 0;
    String.prototype.charCodeAt = function (this: string, i: number) {
      reads++;
      return charCodeAt.call(this, i);
    };
    buildChart(cfg);
    String.prototype.charCodeAt = charCodeAt;
    // 600 labels of 300 digits or more: the walk read about 2,000 characters of each, the pattern test none.
    expect(reads / (C * S)).toBeLessThan(50);
  });
});
