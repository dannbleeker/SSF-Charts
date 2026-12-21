import { afterEach, beforeEach, describe, expect, it } from "vitest";
import { formatNumber } from "../src/core/format";

/**
 * `NUMBER_FORMATTERS` kept every (locale, decimals, style, grouping) it was ever asked for, under a key that
 * held the locale string verbatim: 5,000 distinct locales in a stored config took 1.1 s and the map kept
 * them all. It is now a 64-entry least-recently-used cache, and a key too long to be a real tag is not kept.
 * What is observable is when `Intl.NumberFormat` is constructed, so that is what is counted.
 */
const RealNumberFormat = Intl.NumberFormat;
let built: string[] = [];

let flushes = 0;
beforeEach(() => {
  // The cache outlives a test: push 70 locales nobody else uses through it, so each test starts without
  // the ones the one before left behind (a bounded cache has dropped them; an unbounded one cannot be
  // flushed, which is the point).
  for (let i = 0; i < 70; i++) formatNumber(1, { locale: `en-x-flush${flushes++}` });
  built = [];
  Intl.NumberFormat = new Proxy(RealNumberFormat, {
    construct(target, args, newTarget) {
      built.push(String(args[0]));
      return Reflect.construct(target, args, newTarget);
    },
  });
});
afterEach(() => {
  Intl.NumberFormat = RealNumberFormat;
});

const fmt = (locale: string) => formatNumber(1234.5, { locale, decimals: 1 });
const distinct = (n: number, from = 0) => Array.from({ length: n }, (_, i) => `en-x-l${from + i}`);

describe("the number formatter cache", () => {
  it("builds a formatter once for a locale used again and again", () => {
    for (let i = 0; i < 1000; i++) fmt("de-DE");
    expect(built.filter((l) => l === "de-DE").length).toBe(1);
  });

  it("forgets a locale after 64 others, so 5,000 distinct ones are not all kept", () => {
    fmt("de-DE");
    for (const l of distinct(100)) fmt(l);
    fmt("de-DE");
    expect(built.filter((l) => l === "de-DE").length, "the first locale is still held after 100 others").toBe(2);
  });

  it("keeps the locales a chart really uses while hostile ones stream past", () => {
    fmt("de-DE");
    fmt("da-DK");
    for (const [i, l] of distinct(500).entries()) {
      fmt(l);
      if (i % 10 === 0) {
        fmt("de-DE");
        fmt("da-DK");
      }
    }
    expect(built.filter((l) => l === "de-DE").length).toBe(1);
    expect(built.filter((l) => l === "da-DK").length).toBe(1);
  });

  it("still prints what it always printed after an eviction", () => {
    const first = fmt("de-DE");
    for (const l of distinct(200)) fmt(l);
    expect(fmt("de-DE")).toBe(first);
    expect(first).toBe("1.234,5");
  });

  it("does not keep a key longer than any real tag", () => {
    const huge = "en-x-" + "a".repeat(5000);
    fmt(huge);
    fmt(huge);
    expect(built.filter((l) => l === huge).length).toBe(2);
  });
});
