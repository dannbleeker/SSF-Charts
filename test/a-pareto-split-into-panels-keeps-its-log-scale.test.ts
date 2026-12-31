// @vitest-environment jsdom
/** A Pareto drawn as small multiples has no Pareto in its panels: their axis is logarithmic, and the pane says so. */
import { expect, it } from "vitest";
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
