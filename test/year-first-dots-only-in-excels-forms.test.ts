import { describe, expect, it } from "vitest";
import { parseDateToken, forwardDays } from "../src/core/format";
import { rawCellValue } from "../src/taskpane/cell-number";

const iso = (t: string) => parseDateToken(t)!;
describe("year-first dots: a date only in the forms Excel writes", () => {
  it.each(["2026.01.15", "2026. 1. 15.", "2026.1.15.", "2026. 01. 15", "2026.01.15."])("%s is a date", (t) => {
    expect(parseDateToken(t), t).toBe(iso("2026-01-15"));
  });
  it.each(["2021.3.1", "2022.3.20", "2023.2.1", "2026.1.15", "2026.01.5", "2026.1.5"])("%s stays a label", (t) => {
    expect(parseDateToken(t), t).toBeNull();
    expect(rawCellValue(t).date, t).toBe(false);
  });
  it("a row of versions is no time axis", () => {
    expect(forwardDays(["2021.3.1", "2022.3.20", "2023.2.1"], undefined)).toBeNull();
  });
});

describe("year-first dots with a time of day", () => {
  const day = iso("2026-01-15");
  it.each([
    "2026. 01. 15. 08:00",
    "2026.01.15T08:00",
    "2026.01.15 08:00",
    "2026. 01. 15. 08:00 +02:00",
    "2026.01.15 08:00:30",
    "2026.01.15T08:00+02:00",
  ])("%s is that day", (t) => {
    expect(parseDateToken(t), t).toBe(day);
    expect(rawCellValue(t), t).toEqual({ n: day, date: true });
  });
  it("a version with a time stays a label", () => {
    expect(parseDateToken("2022.3.20 08:00")).toBeNull();
  });
});

describe("2026 01 15 with spaces", () => {
  it("the cell reader takes it as parseDateToken does", () => {
    expect(rawCellValue("2026 01 15")).toEqual({ n: iso("2026-01-15"), date: true });
  });
});

describe("a weekday followed only by digits and marks is a label", () => {
  it.each(["Mon 1", "Mon-1", "Mon/1", "Mon 1-2", "Mon 1, 2", "Mon 1.5", "Mon 100", "Thu 100", "Tue 1", "Sat, 9"])(
    "%s",
    (t) => {
      expect(parseDateToken(t), t).toBeNull();
      expect(rawCellValue(t).date, t).toBe(false);
    },
  );
  it.each(["Mon 15.01.2026", "Mon, 2026-01-15", "Tue, Jan 6, 2026", "Mon 1 Jan 2026"])("%s stays a date", (t) => {
    expect(parseDateToken(t), t).not.toBeNull();
  });
});

describe("a weekday before a very long run of blanks", () => {
  it("is read in time that grows with its length, not with its square", () => {
    const cell = `sun${"\t".repeat(200_000)}x`;
    const start = performance.now();
    expect(parseDateToken(cell)).toBeNull();
    expect(performance.now() - start).toBeLessThan(1000);
  });
});
