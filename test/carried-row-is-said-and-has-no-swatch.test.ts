// @vitest-environment jsdom
import { afterAll, describe, expect, it } from "vitest";
import { installHost, makeSlide } from "./helpers/office-host";
import { $, bootPane, importConfig, sleep } from "./helpers/pane-boot";

afterAll(async () => {
  await sleep(250);
});

const hint = () => $<HTMLElement>("carried-row-hint");
const swatchCaptions = () =>
  [...document.querySelectorAll<HTMLElement>(".series-colors > label")].map((l) => l.textContent);
const cell = (r: number, c: number) =>
  document.querySelector<HTMLInputElement>(`#datasheet input[data-row="${r}"][data-col="${c}"]`)!;
const typeCell = async (r: number, c: number, v: string) => {
  const el = cell(r, c);
  el.value = v;
  el.dispatchEvent(new Event("input", { bubbles: true }));
  await sleep(150);
};
const chart = (kind: string, names: string[]) => ({
  kind,
  data: { categories: ["Q1", "Q2"], series: names.map((name) => ({ name, values: [3, 4] })) },
});

describe("a row the engine draws as error bars or target marks is said, and offers no colour", () => {
  it("a stack of OK / Warning / Error: the Error row is named, with a way to draw it as a series", async () => {
    installHost([makeSlide("s1")]);
    await bootPane();
    await importConfig(chart("stacked", ["OK", "Warning", "Error"]));
    expect(hint().hidden).toBe(false);
    expect(hint().textContent).toBe(
      'The row "Error" is drawn as error bars, not as a series. Rename it to draw it as a series.',
    );
    expect(swatchCaptions(), "a swatch for a row that is no series, and does nothing").toEqual(["OK", "Warning"]);
  });
  it("a Target row says target marks, in a waterfall too", async () => {
    installHost([makeSlide("s1")]);
    await bootPane();
    await importConfig(chart("waterfall", ["Plan", "Target"]));
    expect(hint().textContent).toContain('The row "Target" is drawn as target marks');
    expect(swatchCaptions()).toEqual(["Plan"]);
  });
  it("goes when the row is renamed, and comes back when it is named again", async () => {
    installHost([makeSlide("s1")]);
    await bootPane();
    await importConfig(chart("clustered", ["OK", "Error", "Warning"]));
    expect(hint().hidden).toBe(false);
    await typeCell(2, 0, "Errors");
    expect(hint().hidden).toBe(true);
    expect(hint().textContent).toBe("");
    expect(swatchCaptions()).toEqual(["OK", "Errors", "Warning"]);
    await typeCell(2, 0, "Error");
    expect(hint().hidden).toBe(false);
  });
  it("is not read out again by an edit that leaves it as it was", async () => {
    installHost([makeSlide("s1")]);
    await bootPane();
    await importConfig(chart("stacked", ["OK", "Error"]));
    expect(hint().hidden, "premise: it is showing").toBe(false);
    let writes = 0;
    new MutationObserver(() => writes++).observe(hint(), { childList: true, characterData: true, subtree: true });
    await typeCell(1, 1, "9");
    await typeCell(1, 1, "8");
    await sleep(20);
    expect(writes).toBe(0);
    expect(hint().getAttribute("aria-live")).toBeNull();
    expect(hint().getAttribute("role")).toBeNull();
  });
  it("a second row of a drawn band is said, since the band takes the first", async () => {
    installHost([makeSlide("s1")]);
    await bootPane();
    await importConfig(chart("line", ["A", "Band low", "Band high"]));
    expect(hint().hidden, "a drawn band says nothing").toBe(true);
    await importConfig(chart("line", ["A", "Band low", "Band high", "Band Low"]));
    expect(hint().textContent).toBe(
      'The row "Band Low" is not drawn: the band takes the first row of that name. Rename it to draw it as a series.',
    );
  });
  it("kinds that draw such a row as a series say nothing and offer its swatch", async () => {
    installHost([makeSlide("s1")]);
    await bootPane();
    await importConfig(chart("stacked100", ["OK", "Error"]));
    expect(hint().hidden).toBe(true);
    expect(swatchCaptions()).toEqual(["OK", "Error"]);
  });
  it("100%= and X extent rows are no series and have no swatch; Band rows are none on a line", async () => {
    installHost([makeSlide("s1")]);
    await bootPane();
    await importConfig(chart("line", ["A", "Band low", "Band high"]));
    expect(swatchCaptions()).toEqual(["A"]);
    const mekko = chart("mekko", ["A", "B"]);
    await importConfig({ ...mekko, data: { ...mekko.data, xExtent: [10, 20], hundredPercent: [5, 5] } });
    const firstColumn = [...document.querySelectorAll<HTMLInputElement>('#datasheet input[data-col="0"]')].map(
      (i) => i.value,
    );
    expect(firstColumn, "premise: both special rows are in the sheet").toEqual(
      expect.arrayContaining(["X extent", "100%="]),
    );
    expect(swatchCaptions()).toEqual(["A", "B"]);
  });
  it("Band rows are said where nothing shades them: on an area chart, and on a line with only one of them", async () => {
    installHost([makeSlide("s1")]);
    await bootPane();
    await importConfig(chart("line", ["A", "Band low", "Band high"]));
    expect(hint().hidden, "a line with both rows draws the ribbon").toBe(true);
    await importConfig(chart("area", ["A", "Band low", "Band high"]));
    expect(hint().hidden).toBe(false);
    expect(hint().textContent).toContain('The row "Band low" is not drawn');
    expect(hint().textContent).toContain('The row "Band high" is not drawn');
    expect(swatchCaptions()).toEqual(["A"]);
    await importConfig(chart("line", ["A", "Band low"]));
    expect(hint().textContent).toContain('The row "Band low" is not drawn');
    await importConfig(chart("clustered", ["A", "Band low", "Band high"]));
    expect(hint().hidden, "a kind that draws them as series says nothing").toBe(true);
  });
  it.each(["slope", "bump", "sparkline"])("a %s chart has no ribbon either, and the rows are said", async (look) => {
    installHost([makeSlide("s1")]);
    await bootPane();
    await importConfig({ ...chart("line", ["A", "Band low", "Band high"]), decorations: { [look]: true } });
    expect(hint().textContent).toContain('The row "Band low" is not drawn: a plain line chart (no slope, bump');
  });
});
