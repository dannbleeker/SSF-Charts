import { expect, it } from "vitest";
import { buildChart } from "../src/core/chart";
import type { TextNode } from "../src/core/scene";
import type { ChartConfig } from "../src/core/types";

const names = (categories: string[], values: number[], numberFormat?: object) =>
  buildChart({
    kind: "mekko",
    horizontal: true,
    width: 640,
    height: 360,
    numberFormat,
    data: { categories, series: [{ name: "a", values }] },
  } as ChartConfig)
    .nodes.filter((n): n is TextNode => n.kind === "text" && !!n.name?.startsWith("category-"))
    .map((n) => n.text);

it("reserves the share a name is printed with, not a two-digit stand-in", () => {
  expect(names(["Denmark"], [60])).toEqual(["Denmark (100%)"]);
  const arabic = names(["Europe", "Rest of world"], [60, 40], { locale: "ar-EG" });
  expect(arabic.some((t) => t.includes("…"))).toBe(false);
});
