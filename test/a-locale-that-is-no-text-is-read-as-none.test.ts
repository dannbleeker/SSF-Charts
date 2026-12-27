// @vitest-environment jsdom
import { expect, it } from "vitest";
import { decimalMarkOf, localeTag } from "../src/core/format";
import { stateFromConfig } from "../src/taskpane/pane-state";
import { typedNumber } from "../src/taskpane/cell-number";
import type { ChartConfig } from "../src/core/types";

// Intl walks an object's `length` one by one: ten million took most of a second, and 1e15 never returned.
it.each([[["de-DE"]], [{ length: 1e7 }], [5], [null]])("%j is read as en-US, as the engine reads it", (raw) => {
  const locale = raw as unknown as string;
  expect(localeTag(locale)).toBe("en-US");
  expect(decimalMarkOf(locale)).toBe(".");
  expect(typedNumber("1,500", locale)).toBe(1500);
  const cfg = { kind: "clustered", numberFormat: { locale }, data: { categories: ["A"], series: [] } };
  expect(stateFromConfig(cfg as unknown as ChartConfig).locale).toBe("en-US");
});
