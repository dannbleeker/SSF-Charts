import { expect, it } from "vitest";
import { cellText } from "../src/excel/cell-text";

const header = (value: number, format: string) => cellText(value, format, "####", { label: true, date1904: false });

it("a time of day too wide for its column is the time, not its share of a day", () => {
  expect(header(0.375, "hh:mm")).toBe("09:00");
  expect(header(0.5, "h:mm:ss")).toBe("12:00:00");
});

it("a duration or an elapsed time too wide for its column reads as the format shows it", () => {
  expect(header(5 / 1440, "mm:ss")).toBe("05:00");
  expect(header(12.5 / 86400, "ss.00")).toBe("12.50");
  expect(header(1.5, "[h]:mm")).toBe("36:00");
  expect(header(1.25, "h:mm")).toBe("6:00");
  expect(header(0.60417, "h:mm AM/PM")).toBe("2:30 PM");
});

it("pads the hour, rounds and keeps decimals as the format says", () => {
  expect(header(0.375, "h:mm")).toBe("9:00");
  expect(header(0.2, "[hh]:mm")).toBe("04:48");
  expect(header(0.375 + 0.7 / 86400, "h:mm:ss")).toBe("9:00:01");
  expect(header(0.0001, "mm:ss.0")).toBe("00:08.6");
  expect(header(0.000123, "h:mm:ss.000")).toBe("0:00:10.627");
  expect(header(45000.375 + 0.7 / 86400, "yyyy-mm-dd h:mm:ss")).toBe("2023-03-15 09:00:01");
});

it("a number past the last day Excel has is itself, not an error", () => {
  expect(header(1e302, "h:mm")).toBe("1e+302");
  expect(header(1e302, "h:mm AM/PM")).toBe("1e+302");
  expect(header(1e10, "[h]:mm")).toBe("10000000000");
});

it("a percent header too wide for its column keeps its sign", () => {
  expect(header(0.1, "0%")).toBe("10%");
  expect(header(0.125, "0.0%")).toBe("12.5%");
  expect(header(1 / 3, "0%")).toBe("33%");
});
