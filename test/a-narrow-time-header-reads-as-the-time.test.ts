import { expect, it } from "vitest";
import { cellText } from "../src/excel/cell-text";

const header = (value: number, format: string) => cellText(value, format, "####", { label: true, date1904: false });

it("a time of day too wide for its column is the time, not its share of a day", () => {
  expect(header(0.375, "hh:mm")).toBe("09:00");
  expect(header(0.5, "h:mm:ss")).toBe("12:00:00");
});
