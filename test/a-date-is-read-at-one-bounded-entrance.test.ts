/** A date is read in bounded time whatever it is padded with, and a day that does not exist is refused in any spelling. */
import { describe, expect, it } from "vitest";
import { parseDateToken } from "../src/core/format";

describe("a date token", () => {
  it("is refused at once when no date is that long", () => {
    const at = performance.now();
    for (const tail of ["1", "UTC", "."]) {
      expect(parseDateToken(`Jan 5, 2026 00:00${" ".repeat(200_000)}${tail}`)).toBeNull();
    }
    expect(performance.now() - at).toBeLessThan(1000);
  });

  it.each([
    "Sat,2026-02-31",
    "Sat 2026.02.31",
    "Feb 31 2026 14:30 GMT+2",
    "31-Feb-26 1430",
    "29 Feb 14.30",
    "2026 Feb 31",
    "31 February, 2026",
    "31-02-2026 at 10:00",
    "Feb 31, 2026 kl. 14",
  ])("refuses %s", (text) => {
    expect(parseDateToken(text)).toBeNull();
  });

  it.each(["Sat,2026-02-28", "Sat 2026.02.28", "Feb 28 2026 14:30 GMT+2", "28-Feb-26 1430", "28 Feb 14.30"])(
    "reads %s",
    (text) => {
      expect(parseDateToken(text)).not.toBeNull();
    },
  );
});
