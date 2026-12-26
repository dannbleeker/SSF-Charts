import { expect, it } from "vitest";
import { buildChart } from "../src/core/chart";
import { sampleConfig } from "../src/core/samples";
import type { ChartConfig } from "../src/core/types";

const texts = (numberFormat: unknown) =>
  buildChart({ ...sampleConfig("bubble"), numberFormat } as ChartConfig).nodes.flatMap((n) =>
    n.kind === "text" ? [n.text] : [],
  );

/** The format is copied for every number drawn: a list of 100,000 items in its place kept the engine busy for 14 seconds. */
it("a number format holds nothing but its own fields", () => {
  const plain = texts(undefined);
  const started = performance.now();
  expect(texts(Array.from({ length: 100_000 }, () => 1))).toEqual(plain);
  expect(texts(Object.fromEntries(Array.from({ length: 100_000 }, (_, i) => [`k${i}`, 1])))).toEqual(plain);
  expect(performance.now() - started).toBeLessThan(3000);
});

it("CONTROL: every field it has still counts", () => {
  const drawn = texts({ decimals: 2, suffix: " kg", locale: "de-DE" });
  expect(drawn.some((t) => /,\d\d kg$/.test(t))).toBe(true);
});
