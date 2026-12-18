import { describe, expect, it } from "vitest";
import { excelSerialToISO } from "../src/excel/serial-dates";

describe("Excel serials before the phantom 1900-02-29", () => {
  it("serials 1 and 59 are 1900-01-01 and 1900-02-28", () => {
    expect(excelSerialToISO(1)).toBe("1900-01-01");
    expect(excelSerialToISO(31)).toBe("1900-01-31");
    expect(excelSerialToISO(32)).toBe("1900-02-01");
    expect(excelSerialToISO(59)).toBe("1900-02-28");
  });
  it("serial 60 is Excel's fictitious 1900-02-29 and names no date", () => {
    expect(excelSerialToISO(60)).toBe("");
  });
  it("serials from 61 are unchanged", () => {
    expect(excelSerialToISO(61)).toBe("1900-03-01");
    expect(excelSerialToISO(36526)).toBe("2000-01-01");
    expect(excelSerialToISO(46027)).toBe("2026-01-05");
  });
  it("a fractional serial keeps its day", () => {
    expect(excelSerialToISO(59.75)).toBe("1900-02-28");
    expect(excelSerialToISO(1.5)).toBe("1900-01-01");
  });
  it("the 1904 system is untouched", () => {
    expect(excelSerialToISO(0, true)).toBe("1904-01-01");
    expect(excelSerialToISO(60, true)).toBe("1904-03-01");
  });
});
