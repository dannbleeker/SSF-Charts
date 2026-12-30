// @vitest-environment jsdom
/** A Pareto drawn as small multiples has no Pareto in its panels: their axis is logarithmic, and the pane says so. */
import { expect, it } from "vitest";
import { buildChart } from "../src/core/chart";
import type { ChartConfig } from "../src/core/types";
import { installHost, makeSlide } from "./helpers/office-host";
import { bootPane, importConfig } from "./helpers/pane-boot";

it("keeps Log scale live and greys Axis break", async () => {
  installHost([makeSlide("s1")]);
  await bootPane();
  await importConfig({
    kind: "clustered",
    pareto: true,
    multiples: { columns: 2 },
    logScale: true,
    data: {
      categories: ["a", "b"],
      series: [
        { name: "x", values: [5, 500] },
        { name: "y", values: [7, 700] },
      ],
    },
  });
  const log = [...document.querySelectorAll("label")]
    .find((l) => l.textContent === " log scale")!
    .querySelector("input")!;
  expect(log.disabled).toBe(false);
  expect(document.querySelector<HTMLInputElement>('[aria-label="Axis break from value"]')!.disabled).toBe(true);
});

it("prints a line-only Pareto's values as they are, there being nothing to sort", () => {
  const data = { categories: ["a", "b"], series: [{ name: "x", type: "line", values: [500, 900] }] };
  const texts = buildChart({ kind: "combo", pareto: true, data } as ChartConfig).nodes.flatMap((n) =>
    n.kind === "text" ? [n.text] : [],
  );
  expect(texts).toContain("900");
  expect(texts.filter((t) => t.includes("%"))).toEqual([]);
});

it("keeps Log scale live on a very large Pareto over clustered columns", async () => {
  installHost([makeSlide("s1")]);
  await bootPane();
  await importConfig({
    kind: "clustered",
    pareto: true,
    combo: { columns: "clustered" },
    logScale: true,
    data: {
      categories: Array.from({ length: 4000 }, (_, i) => `c${i}`),
      series: Array.from({ length: 30 }, (_, s) => ({ name: `s${s}`, values: Array.from({ length: 4000 }, () => 5) })),
    },
  });
  const log = [...document.querySelectorAll("label")]
    .find((l) => l.textContent === " log scale")!
    .querySelector("input")!;
  expect(log.disabled).toBe(false);
});
