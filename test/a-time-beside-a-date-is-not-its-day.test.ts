import { describe, expect, it } from "vitest";
import { parseDateToken } from "../src/core/format";

/** A clock time's digits are not the day or the year: round 177 refused real days with a time beside the month. */
describe("a day is judged by its own three parts, in every order, with or without a time", () => {
  const orders = (d: number, y: number) => [
    `${d} Feb ${y}`,
    `Feb ${d} ${y}`,
    `Feb ${d}, ${y}`,
    `${y} Feb ${d}`,
    `${y}-Feb-${d}`,
    `${y} ${d} Feb`,
  ];
  const timed = (text: string) => [text, `${text} 14:30`, `${text}, 09:00:00`, `10:00 ${text}`];

  it.each([2024, 2028, 2000].flatMap((y) => orders(29, y).flatMap(timed)))("reads %s", (text) => {
    expect(parseDateToken(text)).not.toBeNull();
  });

  it.each([
    "Feb 29 14:30 2024",
    "Thu Feb 29 14:30:00 2024",
    "Tue Feb 29 14:00:00 UTC 2028",
    "Tue Feb 29 14:00:00 2028 +0100",
    "29 Feb, 14:00 2028",
    "09:00 Apr 12 2026",
    "14:31 Apr 30 2026",
    "12:00 Apr 15 2026",
    "99-Mar-12",
    "98-May-05",
    "99 Jan 01",
  ])("reads %s", (text) => {
    expect(parseDateToken(text)).not.toBeNull();
  });

  it.each([
    "31 Apr 2026 09 UTC",
    "31-Apr-2026 09 GMT",
    "Apr 31 2026 10 GMT",
    "30 Feb 2026 18 GMT",
    "29 Feb 2025 12 UTC",
    "9 UTC 31 Apr 2026",
  ])("is not fooled by an hour and a zone: refuses %s", (text) => {
    expect(parseDateToken(text)).toBeNull();
  });

  it.each(orders(29, 2025).concat(orders(31, 2026)).flatMap(timed))("refuses %s", (text) => {
    expect(parseDateToken(text)).toBeNull();
  });
});
