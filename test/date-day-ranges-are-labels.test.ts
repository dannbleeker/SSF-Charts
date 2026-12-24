import { afterEach, describe, expect, it, vi } from "vitest";
import { parseDateToken } from "../src/core/format";

/** "Jan 8-14" (a week of a month) read as January 2014 by V8, so a line chart spaced its points by those years. */
const LABELS = [
  "Jan 1-7",
  "Jan 8-14",
  "Jan 15-21",
  "Jan 22-31",
  "1-7 Jan",
  "8-14 January",
  "Jan 1–7",
  "1–7 Jan",
  "Jan 1 - 7",
  "1 - 7 Jan",
  "Mon Jan 1-7",
  "Jan 1-7 2026",
  "Jan 1-7, 2026",
  "1-7 Jan 2026",
  "Jan 28 - Feb 3",
  "28 Jan – 3 Feb",
  "Jan 1, 8, 15",
  "Jan 1,8,15",
  "Jan 1,8",
  "Dec 31-Jan 6",
  "Dec 31–Jan 6",
  "Dec 31 - Jan 6",
  "31 Dec-6 Jan",
  "31 Dec–6 Jan",
  "Dec 24-30",
];
/** Still dates: the same separator twice, a year of four digits, a two-digit year after a comma. */
const DATES = ["Jan-5-2026", "5-Jan-26", "Jan-8-14", "Jan 5, 2026", "Jan 5,2026", "Jan 31, 00", "Jan 5, 6:30", "Jan 5"];

afterEach(() => {
  vi.restoreAllMocks();
});

describe("a month word with a range of days is a label, not a date", () => {
  it.each(LABELS)("%s", (t) => {
    expect(parseDateToken(t)).toBeNull();
  });
  it.each(LABELS)("%s, with a Date.parse that answers NaN as WebKit may", (t) => {
    vi.spyOn(Date, "parse").mockReturnValue(Number.NaN);
    expect(parseDateToken(t)).toBeNull();
  });
  it.each(DATES)("%s stays a date", (t) => {
    expect(parseDateToken(t)).not.toBeNull();
  });
});
