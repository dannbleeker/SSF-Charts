import { afterEach, beforeEach, describe, expect, it } from "vitest";
import { parseDateToken } from "../src/core/format";

/**
 * `DAY_FIRST_LOCALES` kept the day-order answer for every locale string a config named, verbatim: sixty
 * distinct 1 MB locales (a Gantt start "03-01-2026" read with a per-chart locale) kept sixty megabytes. It is
 * now a 64-entry least-recently-used cache and a tag past 128 characters is not kept. What is observable is
 * when `Intl.DateTimeFormat` is constructed.
 */
const Real = Intl.DateTimeFormat;
let built: string[] = [];
let n = 0;
beforeEach(() => {
  for (let i = 0; i < 70; i++) parseDateToken("03-01-2026", `en-x-flush${n++}`); // start from a flushed cache
  built = [];
  Intl.DateTimeFormat = new Proxy(Real, {
    construct(target, args, newTarget) {
      built.push(String(args[0]));
      return Reflect.construct(target, args, newTarget);
    },
  });
});
afterEach(() => {
  Intl.DateTimeFormat = Real;
});
const read = (locale: string) => parseDateToken("03-01-2026", locale);

describe("the day-first locale cache", () => {
  it("asks Intl once for a locale used again and again", () => {
    for (let i = 0; i < 200; i++) read("da-DK");
    expect(built.filter((l) => l === "da-DK").length).toBe(1);
  });

  it("forgets a locale after 64 others", () => {
    read("da-DK");
    for (let i = 0; i < 100; i++) read(`en-x-l${i}`);
    read("da-DK");
    expect(built.filter((l) => l === "da-DK").length).toBe(2);
  });

  it("keeps a locale in use while others stream past, and answers the same after an eviction", () => {
    const first = read("da-DK");
    for (let i = 0; i < 300; i++) {
      read(`en-x-s${i}`);
      if (i % 10 === 0) read("da-DK");
    }
    expect(built.filter((l) => l === "da-DK").length).toBe(1);
    for (let i = 0; i < 100; i++) read(`en-x-t${i}`);
    expect(read("da-DK")).toBe(first);
  });

  it("keeps only the last tag longer than any real one: read again and again, it is asked once", () => {
    const huge = "en-x-" + "abcdefgh-".repeat(20) + "abcdefgh";
    const other = "en-x-" + "zyxwvuts-".repeat(20) + "zyxwvuts";
    for (let k = 0; k < 100; k++) read(huge);
    expect(built.filter((l) => l === huge).length, "100 reads of one long tag").toBe(1);
    read(other);
    read(huge);
    expect(built.filter((l) => l === huge).length, "the slot holds one tag").toBe(2);
  });
});
