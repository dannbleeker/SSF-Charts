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
  expect(header(1.25, "h:mm")).toBe("06:00");
  expect(header(0.60417, "h:mm AM/PM")).toBe("2:30 PM");
});

it("a percent header too wide for its column keeps its sign", () => {
  expect(header(0.1, "0%")).toBe("10%");
  expect(header(0.125, "0.0%")).toBe("12.5%");
});
