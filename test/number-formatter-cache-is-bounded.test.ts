import { afterEach, beforeEach, describe, expect, it } from "vitest";
import { formatNumber, parseDateToken } from "../src/core/format";
import { decimalMark, typedNumber } from "../src/taskpane/cell-number";

/**
 * `NUMBER_FORMATTERS` kept every (locale, decimals, style, grouping) it was ever asked for, under a key that
 * held the locale string verbatim: 5,000 distinct locales in a stored config took 1.1 s and the map kept
 * them all. It is now a 64-entry least-recently-used cache, and a key too long to be a real tag goes in a second
 * cache of eight, and one past 256 characters is read as no locale. (It was not kept at all, and a valid 193-character locale then built a formatter per label:
 * 20,000 labels took 6.2 s against 1.1 s.) What is observable is when `Intl.NumberFormat` is constructed, so that is
 * what is counted.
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

  it("never asks Intl about a tag longer than any locale, and prints as with none", () => {
    const huge = "de-x-" + "aaaa-".repeat(1000) + "a";
    expect(fmt(huge)).toBe("1,234.5");
    expect(decimalMark(huge)).toBe(".");
    expect(typedNumber("1,234.5", huge)).toBe(1234.5);
    expect(parseDateToken("03-01-2026", huge)).toBeNull();
    expect(built.filter((l) => l.length > 256)).toEqual([]);
  });

  it("keeps a long but valid locale: 2,000 formats build the formatter once", () => {
    const long = "en-x-" + "abcdefgh-".repeat(20) + "abcdefgh";
    for (let k = 0; k < 2000; k++) fmt(long);
    expect(built.filter((l) => l === long).length).toBe(1);
  });

  it("keeps each (decimals, style) a chart asks of its one long locale", () => {
    const long = "en-x-" + "abcdefgh-".repeat(20) + "abcdefgh";
    for (let k = 0; k < 50; k++) {
      formatNumber(1.5, { locale: long, decimals: 0 });
      formatNumber(1.5, { locale: long, decimals: 2 });
    }
    expect(built.filter((l) => l === long).length).toBe(2);
  });

  it("holds at most eight long keys, so a stream of them is rebuilt and not kept", () => {
    const longs = Array.from({ length: 50 }, (_, k) => "en-x-" + "abcdefgh-".repeat(20) + "k" + k);
    for (const l of longs) fmt(l);
    fmt(longs[0]);
    expect(built.filter((l) => l === longs[0]).length).toBe(2);
    fmt(longs[49]);
    expect(built.filter((l) => l === longs[49]).length, "the newest is still held").toBe(1);
  });
});
