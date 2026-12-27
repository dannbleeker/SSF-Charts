import { afterEach, describe, expect, it, vi } from "vitest";
import { CHART_TAG, insertSceneIntoSlide, listChartsInDeck } from "../src/render/powerpoint";
import {
  MAX_CONFIG_TAG_CHARS,
  MAX_ORIGIN_TAG_CHARS,
  configTagValue,
  originOf,
  partIdsOf,
} from "../src/render/chart-tags";
import { buildChart, DEFAULT_SIZE } from "../src/core/chart";
import type { ChartConfig } from "../src/core/types";
import { installHost, makeSlide } from "./helpers/office-host";

afterEach(() => vi.unstubAllGlobals());

const tag = (value: string) => ({ value, isNullObject: false }) as never;

/**
 * A tag is read out of a deck the user may not have written, so every reader
 * bounds the raw string BEFORE JSON.parse: a real origin is ~60 bytes, a real
 * parts list is a flat array of short strings, and a real config is at most
 * 4096 x 256 numbers.
 */
describe("the origin tag is bounded before it is parsed", () => {
  it("a real origin still reads", () => {
    expect(originOf(tag("[10.5,20,10.5,20]"))).toEqual({ left: 10.5, top: 20, anchorLeft: 10.5, anchorTop: 20 });
  });

  it("an origin hidden in front of megabytes of padding is refused without being parsed", () => {
    const raw = "[1,2,3,4," + "0,".repeat(8_000_000) + "5]";
    expect(raw.length).toBeGreaterThan(MAX_ORIGIN_TAG_CHARS);
    const t0 = Date.now();
    const r = originOf(tag(raw));
    expect(r).toBeUndefined();
    expect(Date.now() - t0).toBeLessThan(50);
  });

  it("refuses a short tag that is only padded past the bound", () => {
    const pad = " ".repeat(MAX_ORIGIN_TAG_CHARS);
    expect(originOf(tag("[1,2,3,4]" + pad))).toBeUndefined();
  });
});

describe("the parts tag must be a flat array of strings before it is parsed", () => {
  it("a flat list of ids still reads", () => {
    expect(partIdsOf(tag('["3","4","5"]'), "9")).toEqual(["3", "4", "5"]);
  });

  it("2 MiB of nested empty arrays is refused cheaply", () => {
    const raw = "[" + "[],".repeat(600_000) + "[]]";
    expect(raw.length).toBeLessThan(2 * 1024 * 1024);
    const t0 = Date.now();
    expect(partIdsOf(tag(raw), "x")).toBeUndefined();
    expect(Date.now() - t0).toBeLessThan(100);
  });

  it("1M-deep nesting is refused cheaply", () => {
    const raw = "[".repeat(1_000_000) + "]".repeat(1_000_000);
    const t0 = Date.now();
    expect(partIdsOf(tag(raw), "x")).toBeUndefined();
    expect(Date.now() - t0).toBeLessThan(100);
  });

  it("an object or a list holding one is not a list of ids", () => {
    expect(partIdsOf(tag('{"a":["1"]}'), "x")).toBeUndefined();
    expect(partIdsOf(tag('["1",{"a":1}]'), "x")).toBeUndefined();
  });
});

describe("the config tag is bounded at the one reader", () => {
  const cfgTag = (value: string) => ({ value, isNullObject: false });

  it("a real config reads, up to the bound", () => {
    expect(configTagValue(cfgTag('{"kind":"stacked"}'))).toBe('{"kind":"stacked"}');
    expect(configTagValue(cfgTag("x".repeat(MAX_CONFIG_TAG_CHARS)))).toHaveLength(MAX_CONFIG_TAG_CHARS);
  });

  it("covers the largest legitimate config: 4096 x 256 numbers at their longest", () => {
    // -1.7976931348623157e+308 is 24 characters, plus the comma
    expect(MAX_CONFIG_TAG_CHARS).toBeGreaterThan(4096 * 256 * 25);
  });

  it("one nested past any chart is a chart nothing can open, asked before it is parsed", () => {
    const cfg = (z: string) => `{"kind":"stacked","title":"[[ \\\\\\" [[","z":${z}}`;
    const nested = (n: number) => cfg("[".repeat(n) + "]".repeat(n));
    expect(configTagValue(cfgTag(nested(31)))).toBe(nested(31));
    expect(configTagValue(cfgTag(nested(32)))).toBe("{}");
    const text = cfg(JSON.stringify("[".repeat(100)));
    expect(configTagValue(cfgTag(text))).toBe(text);
    const wide = cfg("[" + "[],".repeat(100) + "0]");
    expect(configTagValue(cfgTag(wide))).toBe(wide);
  });

  it("one byte over reads as no config", () => {
    expect(configTagValue(cfgTag("x".repeat(MAX_CONFIG_TAG_CHARS + 1)))).toBeUndefined();
  });

  it("a deck scan does not hand an oversized config to its caller", async () => {
    const small: ChartConfig = {
      kind: "stacked",
      ...DEFAULT_SIZE,
      data: { categories: ["A"], series: [{ name: "S", values: [1] }] },
    };
    const slide = makeSlide("s1");
    installHost([slide], [], slide, (v) => v !== "1.8");
    await insertSceneIntoSlide(buildChart(small), { tagData: JSON.stringify(small) });
    expect((await listChartsInDeck()).charts).toHaveLength(1);
    const anchor = slide.created.find((s) => s.tagStore.get(CHART_TAG))!;
    anchor.tagStore.set(CHART_TAG, JSON.stringify({ ...small, title: "t".repeat(MAX_CONFIG_TAG_CHARS) }));
    expect((await listChartsInDeck()).charts).toHaveLength(0);
  });
});
