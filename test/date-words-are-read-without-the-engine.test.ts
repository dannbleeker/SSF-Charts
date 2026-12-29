import { readFileSync } from "node:fs";
import { afterEach, describe, expect, it, vi } from "vitest";
import { parseDateToken } from "../src/core/format";

/**
 * A month in words ("Jan 2026", "5 March 2026", "Mon, 5 Jan 2026") used to go to `Date.parse`, whose reading of
 * anything but ISO is the engine's own choice. PowerPoint on the Mac runs WebKit, which may answer NaN, and the time
 * axis would then space the categories evenly there and by time on Windows. The shapes a person writes are read by
 * our own code now, so no engine decides.
 *
 * `fixtures/date-word-forms.txt` is every spelling tried, with the answer V8 gave BEFORE the change. Both halves
 * are checked: the answers are the same with the real `Date.parse`, and they are the same with a `Date.parse` that
 * knows ISO and nothing else, except for the few spellings left to the engine, which are named in the fixture and
 * counted here.
 */
const rows = readFileSync("test/fixtures/date-word-forms.txt", "utf8")
  .split("\n")
  .filter((l) => l && !l.startsWith("#"))
  .map((l) => {
    const [text, answer, engine] = l.split("\t");
    return { text, answer: answer === "null" ? null : Number(answer), engine };
  });

/** What is left to `Date.parse`: a spelling too odd to list, by the reason the fixture gives. */
const LEFT_TO_THE_ENGINE = [
  "a point after the day",
  "points between day, month and year",
  "month and day without a space",
  "the year before the day and the month",
  "a year that is not four digits",
  "a signed year",
  "a year said twice",
  "a zone before the time",
  "a clock time the clock does not have",
  "stray punctuation, a sign or a spaced dash",
];

const iso = (d: number | null) => (d == null ? null : new Date(d * 86400000).toISOString().slice(0, 10));

afterEach(() => {
  vi.restoreAllMocks();
});

describe("a month in words is read without Date.parse", () => {
  it("the table is the table (a guard against it being emptied)", () => {
    expect(rows.length).toBeGreaterThan(3500);
    expect(rows.filter((r) => r.answer != null).length).toBeGreaterThan(3000);
  });

  it("every pinned answer still holds with the real Date.parse", () => {
    const bad = rows
      .filter((r) => parseDateToken(r.text) !== r.answer)
      .map((r) => `${JSON.stringify(r.text)} ${r.answer}`);
    expect(bad).toEqual([]);
  });

  it("every spelling we list holds with a Date.parse that answers NaN for everything but ISO", () => {
    const real = Date.parse;
    vi.spyOn(Date, "parse").mockImplementation((s: string) =>
      /^\d{4}-\d{2}(-\d{2})?(?:[T ].*)?$/.test(s.replace(/ UTC$/, "")) ? real(s) : Number.NaN,
    );
    const bad = rows
      .filter((r) => !r.engine)
      .filter((r) => parseDateToken(r.text) !== r.answer)
      .map((r) => `${JSON.stringify(r.text)} ${r.answer}`);
    expect(bad).toEqual([]);
  });

  it("what is left to the engine is a short, named list of odd spellings", () => {
    const reasons = new Set(rows.filter((r) => r.engine).map((r) => r.engine));
    for (const why of reasons) expect(LEFT_TO_THE_ENGINE, why).toContain(why);
    expect(rows.filter((r) => r.engine).length).toBeLessThan(rows.length / 6);
    // None of the common spellings is among them.
    for (const text of [
      "Jan 2026",
      "5 March 2026",
      "Mon, 5 Jan 2026",
      "Jan 5, 2026",
      "5-Jan-2026",
      "2026 Jan 5",
      "15 Dec",
    ])
      expect(rows.find((r) => r.text === text)?.engine, text).toBeUndefined();
  });

  it("asks the engine nothing about the spellings it lists", () => {
    const spy = vi.spyOn(Date, "parse");
    const asked = (t: string) => {
      spy.mockClear();
      parseDateToken(t);
      return spy.mock.calls.length;
    };
    for (const t of [
      "Jan 2026",
      "January 2026",
      "5 March 2026",
      "Mon, 5 Jan 2026",
      "Jan 5, 2026 14:30",
      "15 Dec",
      "5-Jan-26",
    ])
      expect(asked(t), t).toBe(0);
    // ISO is not asked either, and a spelling that is not listed still is.
    expect(asked("2026-01-15")).toBe(0);
    expect(asked("Jan 5 0001")).toBe(1);
  });

  it("reads the days the documentation names", () => {
    const real = Date.parse;
    vi.spyOn(Date, "parse").mockImplementation((s: string) =>
      /^\d{4}-\d{2}(-\d{2})?(?:[T ].*)?$/.test(s.replace(/ UTC$/, "")) ? real(s) : Number.NaN,
    );
    expect(iso(parseDateToken("Jan 2026"))).toBe("2026-01-01");
    expect(iso(parseDateToken("5 March 2026"))).toBe("2026-03-05");
    expect(iso(parseDateToken("Mon, 05 Jan 2026"))).toBe("2026-01-05");
    // No year: 2001, as the manual says.
    expect(iso(parseDateToken("15 Dec"))).toBe("2001-12-15");
    expect(iso(parseDateToken("Jan 5 49"))).toBe("2049-01-05");
    expect(iso(parseDateToken("Jan 5 50"))).toBe("1950-01-05");
    // A day that does not exist is still no date.
    expect(parseDateToken("Feb 29 2023")).toBeNull();
    expect(parseDateToken("Apr 31 2026")).toBeNull();
  });
});

it("reads Sept, the short name in British and Australian settings, wherever Sep is read", () => {
  for (const text of ["01-Sept-26", "5 Sept 2026", "Sept 2026", "Sept-26", "Sept 5", "Mon, 7 Sept 2026"])
    expect(parseDateToken(text), text).toBe(parseDateToken(text.replace("Sept", "Sep")));
  expect(parseDateToken("Sept 2026")).not.toBeNull();
  expect(parseDateToken("Septem 2026")).toBeNull();
  expect(parseDateToken("Sept 8-14")).toBeNull();
});
