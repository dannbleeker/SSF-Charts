/** A weekday or a time beside a date does not let a day that does not exist roll into the next month. */
import { describe, expect, it } from "vitest";
import { parseDateToken } from "../src/core/format";

describe("a date beside a weekday or a time", () => {
  it.each(["Sat, 2026-02-31", "Tue 2026/02/31", "Tue 2026-04-31 10:00", "Feb 31 14:00 2026"])("refuses %s", (text) => {
    expect(parseDateToken(text)).toBeNull();
  });

  it.each(["Sat, 2026-02-28", "Tue 2026/04/30 10:00", "Feb 28 14:00 2026"])("reads %s", (text) => {
    expect(parseDateToken(text)).not.toBeNull();
  });
});
