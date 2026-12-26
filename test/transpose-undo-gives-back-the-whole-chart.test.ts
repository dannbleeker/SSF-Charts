// @vitest-environment jsdom
import { afterAll, describe, expect, it } from "vitest";
import { installHost, makeSlide } from "./helpers/office-host";
import { $, bootPane, sleep } from "./helpers/pane-boot";
import type { ChartConfig } from "../src/core/types";

afterAll(async () => {
  await sleep(250);
});

const key = (k: string) =>
  document.dispatchEvent(new KeyboardEvent("keydown", { key: k, ctrlKey: true, bubbles: true, cancelable: true }));
const transpose = () =>
  [...document.querySelectorAll<HTMLButtonElement>("#datasheet button")]
    .find((b) => b.textContent === "⇄ Transpose")!
    .click();
const exported = (): ChartConfig => {
  $("json-export").click();
  return JSON.parse(($("json-io") as HTMLTextAreaElement).value) as ChartConfig;
};

/**
 * Ctrl+Z after a ⇄ Transpose has to give back the chart as it was: every field of the exported config, not the cells alone. The
 * chart carries a nudged label, a highlighted point, a hatch, a CAGR arrow, a difference arrow, a callout, a band and a variance
 * tier, on a sheet that is square (3 x 3) and on one that is not (3 series x 4 categories).
 */
describe("Ctrl+Z after a Transpose", () => {
  const rich = (nSeries: number, nCats: number): ChartConfig =>
    ({
      kind: "clustered",
      data: {
        categories: ["A", "B", "C", "D"].slice(0, nCats),
        series: ["S1", "S2", "S3"].slice(0, nSeries).map((name, i) => ({
          name,
          values: Array.from({ length: nCats }, (_, c) => 10 + i * 3 + c),
          color: ["#ff0000", "#00ff00", "#0000ff"][i],
          ...(i === 0 ? { colors: ["#111111", null, "#222222"].concat(nCats > 3 ? [null] : []) } : {}),
          ...(i === 1 ? { pattern: "diagonal" } : {}),
        })),
      },
      labelOffsets: { "label-0-1": { dx: 4, dy: -6 } },
      decorations: {
        cagr: { from: 0, to: 2, series: 1 },
        difference: { from: 0, to: 2 },
        callouts: [{ text: "Note", category: 1, series: 0 }],
        bands: [{ axis: "y", from: 11, to: 13 }],
        variance: { actual: 0, reference: 1 },
      },
    }) as unknown as ChartConfig;
  for (const [label, s, c] of [
    ["square", 3, 3],
    ["not square", 3, 4],
    ["not square, more series than categories", 3, 2],
  ] as const) {
    it(`${label}: the exported chart is the same as before`, async () => {
      installHost([makeSlide("s1")]);
      await bootPane();
      ($("json-io") as HTMLTextAreaElement).value = JSON.stringify(rich(s, c));
      $("json-import").click();
      await sleep(60);
      const before = exported();
      // The chart really carries every field, and the Transpose really changed it: otherwise this proves nothing.
      expect(before.labelOffsets, "set-up: labelOffsets").toBeDefined();
      for (const f of ["cagr", "difference", "callouts", "bands", "variance"] as const)
        expect(before.decorations?.[f], `set-up: ${f}`).toBeDefined();
      expect(before.data.series[0].colors, "set-up: highlighted point").toBeDefined();
      transpose();
      await sleep(60);
      expect(exported().data.categories, "the Transpose did nothing").not.toEqual(before.data.categories);
      key("z");
      await sleep(60);
      expect(exported()).toEqual(before);
      key("y");
      await sleep(60);
      key("z");
      await sleep(60);
      expect(exported(), "after redo and undo").toEqual(before);
    });
  }

  it("leaves off an arrow that was unticked just before the Transpose", async () => {
    installHost([makeSlide("s1")]);
    await bootPane();
    ($("json-io") as HTMLTextAreaElement).value = JSON.stringify(rich(3, 4));
    $("json-import").click();
    await sleep(60);
    const tick = [...document.querySelectorAll<HTMLLabelElement>("label")]
      .find((l) => /CAGR arrow/.test(l.textContent ?? ""))!
      .querySelector<HTMLInputElement>("input[type=checkbox]")!;
    expect(tick.checked).toBe(true);
    tick.click();
    await sleep(60);
    const before = exported();
    expect(before.decorations?.cagr).toBeUndefined();
    transpose();
    await sleep(60);
    key("z");
    await sleep(60);
    expect(exported()).toEqual(before);
  });
});
