import { describe, expect, it } from "vitest";
import { parseDateToken } from "../src/core/format";

describe("parseDateToken reads a four-digit year as written", () => {
  it("0001-01-01 is epoch day -719162, not 1901", () => {
    expect(parseDateToken("0001-01-01")).toBe(-719162);
  });
  it("0099-12-31 and 0050-06-15 are not moved into the 1900s", () => {
    expect(new Date(parseDateToken("0099-12-31")! * 86400000).getUTCFullYear()).toBe(99);
    expect(new Date(parseDateToken("0050-06")! * 86400000).getUTCFullYear()).toBe(50);
  });
  it("a day that does not exist in a low year is still refused", () => {
    expect(parseDateToken("0100-02-29")).toBeNull();
    expect(parseDateToken("0004-02-29")).not.toBeNull();
  });
  it("ordinary years and the two-digit rules are unchanged", () => {
    expect(parseDateToken("2026-01-15")).toBe(20468);
    expect(parseDateToken("1970-01-01")).toBe(0);
    expect(parseDateToken("Jan-24")).toBe(parseDateToken("2024-01-01"));
    expect(parseDateToken("Jan-99")).toBe(parseDateToken("1999-01-01"));
    expect(parseDateToken("03-01-26", "da-DK")).toBe(parseDateToken("2026-01-03"));
  });
});
