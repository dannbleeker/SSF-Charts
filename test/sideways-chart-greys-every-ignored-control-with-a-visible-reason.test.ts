// @vitest-environment jsdom
import { describe, expect, it } from "vitest";
import { installHost, makeSlide } from "./helpers/office-host";
import { sampleConfig } from "../src/core/samples";
import { buildChart } from "../src/core/chart";
import { bootPane, exportCfg, importConfig, optionLabel } from "./helpers/pane-boot";

/**
 * A sideways chart skips its decoration stage (chart.ts `skipDecor`): the Grand total, the CAGR and Difference arrows and the
 * Value lines are not drawn, as the value axis is never broken or logarithmic. Round 64 greyed the last two; the others stayed
 * live and did nothing. All of them are disabled now, and the reason is a visible line under each group that holds one, so a
 * keyboard or screen reader user gets it too (a title on a disabled control reaches neither).
 */
const horizontalBox = () => optionLabel("Horizontal").querySelector<HTMLInputElement>("input")!;
const tick = async (box: HTMLInputElement, on: boolean) => {
  box.checked = on;
  box.dispatchEvent(new Event("change", { bubbles: true }));
  await new Promise((r) => setTimeout(r, 60));
};
const inputsOf = (label: string) => [...optionLabel(label).querySelectorAll<HTMLInputElement>("input, select")];
const notes = () => [...document.querySelectorAll<HTMLElement>("#options .sideways-reason")];

const arrows = {
  cagr: { from: 0, to: 2 },
  difference: { from: 0, to: 2 },
  valueLines: [{ mode: "value", value: 30 }],
  grandTotal: true,
};

describe("a sideways chart's ignored controls", () => {
  it("are disabled, keep their values, and are explained in one visible line per group", async () => {
    installHost([makeSlide("s1")]);
    await bootPane();
    const base = sampleConfig("clustered") as any;
    await importConfig({ ...base, decorations: { ...base.decorations, ...arrows } });
    const mine = ["Grand total", "CAGR arrow", "Difference arrow", "Value line"];
    for (const l of mine) for (const el of inputsOf(l)) expect(el.disabled, l).toBe(false);
    expect(notes().every((n) => n.hidden)).toBe(true);

    await tick(horizontalBox(), true);
    for (const l of mine) {
      expect(inputsOf(l).length, l).toBeGreaterThan(0);
      for (const el of inputsOf(l)) expect(el.disabled, l).toBe(true);
    }
    // Labels (Grand total), Axes (break, log scale) and Analysis hold one each, and each is visible and says why.
    expect(notes().map((n) => n.closest("details")!.dataset.group)).toEqual(["labels", "axes", "analysis"]);
    for (const n of notes()) {
      expect(n.hidden).toBe(false);
      expect(n.textContent).toMatch(/sideways chart.*Horizontal off/);
    }

    await tick(horizontalBox(), false);
    for (const l of mine) for (const el of inputsOf(l)) expect(el.disabled, l).toBe(false);
    expect(notes().every((n) => n.hidden)).toBe(true);
    const out = exportCfg();
    expect(out.decorations).toMatchObject(arrows);
  }, 30_000);

  it("are not greyed on a kind that cannot rotate, where Horizontal does nothing", async () => {
    installHost([makeSlide("s1")]);
    await bootPane();
    await importConfig({ ...(sampleConfig("violin") as any), horizontal: true });
    const cagr = inputsOf("CAGR arrow");
    expect(cagr.length).toBeGreaterThan(0);
    expect(cagr.some((el) => el.disabled)).toBe(false);
    expect(notes().every((n) => n.hidden)).toBe(true);
  }, 30_000);

  it("are the engine's own ignorance: each changes an upright chart and not a sideways one", () => {
    const scene = (c: unknown) => JSON.stringify(buildChart(c as any).nodes);
    const options: Record<string, (c: any) => any> = {
      grandTotal: (c) => ({ ...c, decorations: { ...c.decorations, grandTotal: true } }),
      cagr: (c) => ({ ...c, decorations: { ...c.decorations, cagr: { from: 0, to: 2 } } }),
      difference: (c) => ({ ...c, decorations: { ...c.decorations, difference: { from: 0, to: 2 } } }),
      valueLines: (c) => ({ ...c, decorations: { ...c.decorations, valueLines: [{ mode: "mean" }] } }),
    };
    const base = sampleConfig("clustered") as any;
    for (const [name, set] of Object.entries(options)) {
      const plain = { ...base, decorations: { ...base.decorations, [name]: undefined } };
      expect(scene(set(plain)), `${name} upright`).not.toBe(scene(plain));
      expect(scene({ ...set(plain), horizontal: true }), `${name} sideways`).toBe(
        scene({ ...plain, horizontal: true }),
      );
    }
  });
});
