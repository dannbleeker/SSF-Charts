import { describe, expect, it } from "vitest";
import { cellText } from "../src/excel/cell-text";

/**
 * A header that shows day and hour ("1/5/2026 10:30") reads as another day than the cell holds, so the ISO day stood in for it,
 * and every hour of the day came out under one name.
 */
const label = (serial: number, shown: string, format = "m/d/yyyy h:mm") =>
  cellText(serial, format, shown, { label: true, date1904: false });

describe("a date header with a time of day", () => {
  it("keeps the hour when the ISO day stands in for the text shown", () => {
    expect([
      label(46027.4375, "05-01-2026 10:30", "dd-mm-yyyy hh:mm"),
      label(46027.5, "05-01-2026 12:00", "dd-mm-yyyy hh:mm"),
      label(46027.75, "05-01-2026 18:00", "dd-mm-yyyy hh:mm"),
    ]).toEqual(["2026-01-05 10:30", "2026-01-05 12:00", "2026-01-05 18:00"]);
    expect(label(46027 + 37805 / 86400, "05-01-2026 10:30:05", "dd-mm-yyyy hh:mm:ss")).toBe("2026-01-05 10:30:05");
    expect(label(46027 + 86399 / 86400, "05-01-2026 23:59", "dd-mm-yyyy hh:mm")).toBe("2026-01-05 23:59");
  });

  it("keeps the hour in a column too narrow to show it", () => {
    expect([10, 12].map((h) => label(46027 + h / 24, "########"))).toEqual(["2026-01-05 10:00", "2026-01-05 12:00"]);
  });

  it("counts a column filled down by 1/24 hour by hour, midnight included", () => {
    let at = 46027;
    for (let i = 0; i < 5000; i++, at += 1 / 24)
      expect(label(at, "########")).toBe(
        new Date(Date.UTC(2026, 0, 5, i)).toISOString().slice(0, 16).replace("T", " "),
      );
  });

  it("reads the hour of Excel's last days", () => {
    expect(label(2958465.25, "########")).toBe("9999-12-31 06:00");
  });

  it("is the day alone where the format shows no hour", () => {
    expect(label(46027.4375, "05-01-2026", "dd-mm-yyyy")).toBe("2026-01-05");
  });

  it("is the text shown where that names the day", () => {
    expect(label(46037.4375, "1/15/2026 10:30")).toBe("1/15/2026 10:30");
  });
});
