// @vitest-environment jsdom
/**
 * A CONTROL THAT WOULD CHANGE NOTHING IS GREYED OUT AND SAYS WHY (nit 4), AND KEEPS WHAT IT HOLDS.
 *
 * The kind x control table (options-panel-no-dead-controls.test.ts) holds on the data each control needs. Changing every control on
 * every kind's plain sample, and again on the data variants of that test, left these controls that bite on no plain sample:
 *  - "grouped" sunburst categories ("EMEA | Nordics") print names and no values, so Decimals, Suffix and Thousands separator do
 *    nothing: DISABLED here, with the reason, and only while the categories are grouped (the data decides, not the kind);
 *  - the rest need a choice of the person's that no data decides: a second series (Difference arrow, Label content), grouped
 *    rows (boxplot Series labels), a bar glyph (tilemap Series labels), a clustered base (combo log scale), and number formats
 *    that need fractional or thousands values to show. They are live, because greying them for a short sample would hide the
 *    control exactly when the person is about to add that data.
 */
import { describe, expect, it } from "vitest";
import { installHost, makeSlide } from "./helpers/office-host";
import { CHART_KINDS, sampleConfig } from "../src/core/samples";
import { numberFormatDeadReason } from "../src/taskpane/options-panel";
import { $, bootPane, sleep } from "./helpers/pane-boot";

type El = HTMLInputElement | HTMLSelectElement;
const nf = () => [...document.querySelectorAll<El>("#options [data-nf-control]")];
const note = () => document.querySelector<HTMLElement>("#options .dead-reason")!;

async function load(cfg: unknown) {
  ($("json-io") as HTMLTextAreaElement).value = JSON.stringify(cfg);
  $("json-import").click();
  await sleep(60);
}

describe("number-format controls on a sunburst", () => {
  it("are disabled with the reason while the categories name a parent, and live on flat ones", async () => {
    installHost([makeSlide("s1")]);
    await bootPane();
    const sample = sampleConfig("sunburst") as any;
    expect(
      sample.data.categories.some((c: string) => c.includes("|")),
      "the sample is grouped",
    ).toBe(true);
    await load(sample);
    expect(
      nf()
        .map((e) => e.dataset.nfControl)
        .sort(),
    ).toEqual(["decimals", "grouping", "suffix"]);
    for (const e of nf()) {
      expect(e.disabled, e.dataset.nfControl).toBe(true);
      expect(e.title).toMatch(/Not used here: a sunburst with parent names/);
    }
    expect(note().hidden).toBe(false);
    expect(note().textContent).toMatch(/prints no values/);

    const flat = JSON.parse(JSON.stringify(sample));
    flat.data.categories = flat.data.categories.map((c: string, i: number) => `${c.split("|").pop()!.trim()} ${i}`);
    await load(flat);
    for (const e of nf()) {
      expect(e.disabled, e.dataset.nfControl).toBe(false);
      expect(e.title).toBe("");
    }
    expect(note().hidden).toBe(true);
  });

  it("are live again when the name that gave a parent is undone, and disabled again when it is redone", async () => {
    installHost([makeSlide("s1")]);
    await bootPane();
    const flat = JSON.parse(JSON.stringify(sampleConfig("sunburst")));
    flat.data.categories = flat.data.categories.map((_: string, i: number) => `C${i}`);
    await load(flat);
    const dead = () => nf().map((e) => e.disabled);
    const head = document.querySelector<HTMLInputElement>('#datasheet input[data-row="0"][data-col="1"]')!;
    head.focus();
    head.value = "G | A";
    head.dispatchEvent(new Event("input", { bubbles: true }));
    await sleep(60);
    expect(dead()).toEqual([true, true, true]);
    const press = (key: string) =>
      document.dispatchEvent(new KeyboardEvent("keydown", { key, ctrlKey: true, bubbles: true }));
    press("z");
    expect(dead()).toEqual([false, false, false]);
    press("y");
    expect(dead()).toEqual([true, true, true]);
  });

  it("keeps the value typed while the control is greyed out, and the chart still has it", async () => {
    installHost([makeSlide("s1")]);
    await bootPane();
    const flat = JSON.parse(JSON.stringify(sampleConfig("sunburst")));
    flat.data.categories = flat.data.categories.map((c: string, i: number) => `${c.split("|").pop()!.trim()} ${i}`);
    flat.numberFormat = { decimals: 2, suffix: "m" };
    await load(flat);
    const suffix = () => nf().find((e) => e.dataset.nfControl === "suffix") as HTMLInputElement;
    expect(suffix().value).toBe("m");
    const grouped = JSON.parse(JSON.stringify(flat));
    grouped.data.categories = grouped.data.categories.map((c: string, i: number) => `Grp ${i % 2} | ${c}`);
    await load(grouped);
    expect(suffix().disabled).toBe(true);
    expect(suffix().value, "the suffix is still in the box").toBe("m");
  });

  it("CONTROL: the Thousands separator box of other kinds is on the pane and not disabled", async () => {
    installHost([makeSlide("s1")]);
    await bootPane();
    for (const kind of ["clustered", "pie", "treemap", "radar", "line"]) {
      await load(sampleConfig(kind as never));
      const label = [...document.querySelectorAll<HTMLLabelElement>("#options label, #options div.wide")].find((l) =>
        /Thousands separator/.test(l.textContent ?? ""),
      );
      const box = label?.querySelector<HTMLInputElement>("input[type=checkbox]");
      expect(box, `${kind} has the box`).toBeTruthy();
      expect(box!.disabled, kind).toBe(false);
    }
  });

  it("the reason is asked of the data and the kind only: grouped names on a sunburst, nothing else", () => {
    for (const k of CHART_KINDS.map((c) => c.kind as string).filter((k) => k !== "sunburst"))
      expect(
        numberFormatDeadReason(k, () => ["A | B"]),
        k,
      ).toBeUndefined();
    expect(numberFormatDeadReason("sunburst", () => ["A", "B"])).toBeUndefined();
    expect(numberFormatDeadReason("sunburst", () => ["A | B"])).toMatch(/prints no values/);
  });
});
