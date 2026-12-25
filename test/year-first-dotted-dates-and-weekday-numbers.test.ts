import { describe, expect, it } from "vitest";
import { rawCellValue } from "../src/taskpane/cell-number";
import { forwardDays, parseDateToken } from "../src/core/format";

/** "2026.01.15" is how Korean, Hungarian and Japanese Excel write a date; "Mon 1" is no date at all. */
describe("year first with dots", () => {
  const iso = parseDateToken("2026-01-15")!;
  it.each(["2026.01.15", "2026.1.15", "2026. 01. 15.", "2026. 1. 15", "2026.01.15."])(
    "%s reads as 15 January 2026",
    (t) => {
      expect(parseDateToken(t), t).toBe(iso);
      expect(rawCellValue(t)).toEqual({ n: iso, date: true });
    },
  );
  it("a real calendar day only", () => {
    expect(parseDateToken("2026.02.30")).toBeNull();
    expect(parseDateToken("2026.13.01")).toBeNull();
  });
  it("2026.01 and 2026.5 stay numbers", () => {
    expect(rawCellValue("2026.01")).toEqual({ n: 2026.01, date: false });
    expect(parseDateToken("2026.01")).toBeNull();
  });
  it("a time axis of such categories is a time axis", () => {
    expect(forwardDays(["2026.01.15", "2026.02.15"])).toEqual([
      parseDateToken("2026-01-15"),
      parseDateToken("2026-02-15"),
    ]);
    expect(forwardDays(["2026. 01. 15.", "2026. 02. 15."])).not.toBeNull();
  });
});

describe("a weekday and a bare number", () => {
  it.each(["Mon 1", "Tue 1", "Wed 15", "Thursday 3", "Fri. 2", "Sat, 9"])("%s is no date", (t) => {
    expect(parseDateToken(t), t).toBeNull();
    expect(rawCellValue(t).date, t).toBe(false);
  });
  it("a weekday with a month is still a date", () => {
    expect(parseDateToken("Mon 1 Jan 2026")).not.toBeNull();
    expect(parseDateToken("Tue, Jan 6, 2026")).not.toBeNull();
  });
});
