// @vitest-environment jsdom
import { afterEach, describe, expect, it, vi } from "vitest";
import { installHost, makeSlide } from "./helpers/office-host";
import { sampleConfig } from "../src/core/samples";
import { displayHex, RGB_FUNCTION } from "../src/taskpane/colour-display";
import { isReadableColor, MAX_COLOUR_CHARS, toRgb } from "../src/core/color";
import { alphaOf, hex } from "../skill/scripts/pptx-paint.mjs";
import { bootPane, exportCfg, importConfig } from "./helpers/pane-boot";

/**
 * A series colour of "rgb(1" and 40,000 spaces froze the pane for 6.4 seconds: the swatch reader's
 * `\s*[, ]\s*` could split a run of blanks two ways at every position. The pattern is now linear and no
 * pattern is run on a colour longer than any colour is. These tests count what is run, and compare how the
 * pattern grows, rather than time one run against a limit: CI under coverage is slow.
 */
const HOSTILE = "rgb(1" + " ".repeat(40_000) + "x";

/** The longest string any regular expression is asked to read while `run` runs. */
function longestRegexInput(run: () => void): number {
  const original = RegExp.prototype.exec;
  let longest = 0;
  const spy = vi.spyOn(RegExp.prototype, "exec").mockImplementation(function (this: RegExp, text: string) {
    longest = Math.max(longest, String(text).length);
    // A long input is not run: the answer is "no match", and the test needs only to know it was asked.
    return String(text).length > 5_000 ? null : original.call(this, text);
  });
  try {
    run();
  } finally {
    spy.mockRestore();
  }
  return longest;
}

afterEach(() => vi.restoreAllMocks());

describe("the swatch reader is capped and linear", () => {
  it("runs no pattern on a colour longer than the cap, and shows no swatch for it", () => {
    let shown: string | null = "unset";
    const longest = longestRegexInput(() => {
      shown = displayHex(HOSTILE);
    });
    expect(shown).toBeNull();
    expect(longest).toBeLessThanOrEqual(MAX_COLOUR_CHARS);
  });

  it("the rgb() pattern grows linearly with a run of blanks", () => {
    expect(RGB_FUNCTION, "the pattern is exported for this test").toBeInstanceOf(RegExp);
    // Per-run cost, with enough runs that the shorter size is measurable: a run eight times as long costs about 8 times
    // as much for a linear pattern and about 64 times for a quadratic one. The bound sits between, at 24.
    const cost = (blanks: number): number => {
      const text = "rgb(1" + " ".repeat(blanks) + "x";
      let runs = 1;
      for (;;) {
        const t0 = performance.now();
        for (let i = 0; i < runs; i++) RGB_FUNCTION.exec(text);
        const ms = performance.now() - t0;
        if (ms >= 8 || runs >= 1 << 20) return ms / runs;
        runs *= 2;
      }
    };
    const ratios = [1, 2, 3].map(() => cost(16_000) / cost(2_000));
    expect(Math.min(...ratios)).toBeLessThan(24);
  });
});

describe("the engine reads no colour longer than the cap", () => {
  /** A well-formed rgb() colour of exactly `length` characters: the padding sits between the first two numbers. */
  const padded = (length: number) => "rgb(1," + " ".repeat(length - 10) + "2,3)";

  it("a colour over MAX_COLOUR_CHARS is no colour, at the length and not before", () => {
    expect(isReadableColor(padded(MAX_COLOUR_CHARS))).toBe(true);
    expect(isReadableColor(padded(MAX_COLOUR_CHARS + 1))).toBe(false);
    // Padding outside the colour is trimmed first, so it does not count against it.
    expect(isReadableColor("#fff" + " ".repeat(MAX_COLOUR_CHARS))).toBe(true);
    expect(isReadableColor(HOSTILE)).toBe(false);
    expect(toRgb(padded(MAX_COLOUR_CHARS + 1))).toEqual(toRgb("not a colour"));
    expect(toRgb(padded(MAX_COLOUR_CHARS))).toEqual([1, 2, 3]);
  });

  it("the deck writer reads the same lengths, so the two sinks stay in step", () => {
    expect(hex(padded(MAX_COLOUR_CHARS))).toBe("010203");
    expect(hex(padded(MAX_COLOUR_CHARS + 1))).toBe(hex("not a colour"));
    const alpha = (length: number) => "rgba(1,2,3," + " ".repeat(length - 15) + "0.5)";
    expect(alphaOf(alpha(MAX_COLOUR_CHARS))).toBe(0.5);
    expect(alphaOf(alpha(MAX_COLOUR_CHARS + 1))).toBe(1);
  });
});

describe("every colour the chart draws still gets its swatch", () => {
  const cases: [string, string][] = [
    ["#abc", "#aabbcc"],
    ["#AABBCC", "#aabbcc"],
    ["red", "#ff0000"],
    [" Red ", "#ff0000"],
    ["rgb(10, 20, 200)", "#0a14c8"],
    ["rgb(10,20,200)", "#0a14c8"],
    ["rgb(10 20 200)", "#0a14c8"],
    ["rgb(  10  ,  20  ,  200  )", "#0a14c8"],
    ["rgb(10  20   200)", "#0a14c8"],
    ["rgba(10, 20, 200, 0.5)", "#0a14c8"],
    ["rgba(10,20,200,.5)", "#0a14c8"],
    ["rgb(10 20 200 / 50%)", "#0a14c8"],
    ["RGBA(10 , 20 , 200 , 1)", "#0a14c8"],
  ];
  for (const [input, want] of cases)
    it(JSON.stringify(input), () => {
      expect(displayHex(input)).toBe(want);
    });
  it("a spelling that is not a colour is still none", () => {
    for (const bad of [
      "rgb(10,,20,200)",
      "rgb(10 20)",
      "rgb(10;20;200)",
      "rgb(1 2 3",
      "rgb(1234 2 3)",
      "notacolor",
      "constructor",
      "__proto__",
      "",
    ])
      expect(displayHex(bad), bad).toBeNull();
  });
});

describe("the pane keeps no 40,000-character series colour", () => {
  it("drops it at the gate and still shows the other series' swatches", async () => {
    installHost([makeSlide("s1")]);
    await bootPane();
    const base: any = sampleConfig("clustered");
    const series = base.data.series.map((s: any, i: number) => ({ ...s, color: i === 0 ? HOSTILE : "#abc" }));
    await importConfig({ ...base, data: { ...base.data, series } });
    const out = exportCfg().data.series.map((s: any) => s.color);
    expect(out[0], "the long colour").toBeUndefined();
    expect(out[1], "the ordinary one is kept as written").toBe("#abc");
  }, 60_000);
});
