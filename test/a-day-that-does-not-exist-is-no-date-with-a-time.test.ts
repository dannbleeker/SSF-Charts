import { describe, expect, it } from "vitest";
import { parseDateToken } from "../src/core/format";

describe("a day its month does not have is no date, with a time of day as without", () => {
  it.each([
    "30 Feb 2026 10:00",
    "29-Feb-27 08:30",
    "Sep 31, 2026 9:00 AM",
    "Mon, 30 Feb 2026 10:00",
    "2026 Feb 30 10:00",
    "2026/02/30 10:00",
    "2026/2/30 09:30:00",
    "2026-02-30 10:00",
    "2026 02 30 10:00",
    "30 Feb 26",
    "Sep 31, 00",
  ])("%s", (cell) => expect(parseDateToken(cell)).toBeNull());

  it.each([
    "28 Feb 2026 10:00",
    "29-Feb-28 08:30",
    "Sep 30, 2026 9:00 AM",
    "2026/02/28 10:00",
    "2026/12/31 24:00",
    "2026-02-28T24:00",
  ])("%s is one still", (cell) => expect(parseDateToken(cell)).not.toBeNull());
});
