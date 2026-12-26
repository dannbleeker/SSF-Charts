// @vitest-environment jsdom
import { describe, expect, it } from "vitest";
import { installHost, makeSlide } from "./helpers/office-host";
import { sampleConfig } from "../src/core/samples";
import { buildChart } from "../src/core/chart";
import { bootPane, exportCfg, importConfig, optionLabel, typeInto } from "./helpers/pane-boot";

/**
 * A sideways chart's value axis is never broken and never logarithmic (the layouts read neither with Horizontal on), and
 * the pane kept both boxes live. They are now disabled while Horizontal is on, with the reason on them, and keep what was
 * typed.
 */
const boxes = () => [...optionLabel("Axis break").querySelectorAll<HTMLInputElement>("input")];
const logBox = () => optionLabel("Axis title").querySelector<HTMLInputElement>("input[type=checkbox]")!;
const horizontalBox = () => optionLabel("Horizontal").querySelector<HTMLInputElement>("input")!;
const tick = async (box: HTMLInputElement, on: boolean) => {
  box.checked = on;
  box.dispatchEvent(new Event("change", { bubbles: true }));
  await new Promise((r) => setTimeout(r, 60));
};

describe("Axis break and Log scale on a sideways chart", () => {
  it("are disabled with a reason while Horizontal is on, and keep their values", async () => {
    installHost([makeSlide("s1")]);
    await bootPane();
    await importConfig(sampleConfig("clustered"));
    expect(boxes().map((b) => b.disabled)).toEqual([false, false]);
    expect(logBox().disabled).toBe(false);
    await typeInto(boxes()[0], "100");
    await typeInto(boxes()[1], "700");

    await tick(horizontalBox(), true);
    expect(boxes().map((b) => b.disabled)).toEqual([true, true]);
    expect(logBox().disabled).toBe(true);
    expect(optionLabel("Axis break").title).toContain("sideways");
    expect(logBox().title).toContain("sideways");

    await tick(horizontalBox(), false);
    expect(boxes().map((b) => b.disabled)).toEqual([false, false]);
    expect(logBox().disabled).toBe(false);
    expect(boxes().map((b) => b.value)).toEqual(["100", "700"]);
    expect(optionLabel("Axis break").title).toBe("");
    expect(exportCfg().axisBreak).toEqual({ from: 100, to: 700 });
  }, 30_000);

  it("are disabled when a sideways chart is loaded", async () => {
    installHost([makeSlide("s1")]);
    await bootPane();
    await importConfig({ ...sampleConfig("clustered"), horizontal: true, axisBreak: { from: 100, to: 700 } });
    expect(boxes().map((b) => b.disabled)).toEqual([true, true]);
    expect(boxes().map((b) => b.value)).toEqual(["100", "700"]);
  }, 30_000);

  it("take the foot Same scale gave the logarithmic axis with them, and leave one that was typed", async () => {
    installHost([makeSlide("s1")]);
    await bootPane();
    const log = { ...sampleConfig("clustered"), logScale: true };
    const min = () => optionLabel("Axis scale min").querySelector<HTMLInputElement>("input")!.value;
    for (const [box, on] of [
      [logBox, false],
      [horizontalBox, true],
    ] as const) {
      await importConfig({ ...log, scale: { min: 100, max: 10000, autoMin: 100, autoMax: 10000 } } as any);
      expect(min()).toBe("100");
      await tick(box(), on);
      expect(min()).toBe("");
      expect(exportCfg().scale).toEqual({ max: 10000, autoMax: 10000 });
      await importConfig({ ...log, scale: { min: 100, max: 10000 } } as any);
      await tick(box(), on);
      expect(min()).toBe("100");
    }
  }, 30_000);

  it("are the engine's own ignorance: the break changes an upright chart and not a sideways one", () => {
    const base = { ...sampleConfig("clustered"), axisBreak: undefined } as any;
    const broken = { ...base, axisBreak: { from: 100, to: 700 } };
    const scene = (c: unknown) => JSON.stringify(buildChart(c as any).nodes);
    const wide = (c: any) => ({ ...c, data: { ...c.data, series: [{ name: "S", values: [20, 30, 25, 900] }] } });
    expect(scene(wide(broken))).not.toBe(scene(wide(base)));
    expect(scene({ ...wide(broken), horizontal: true })).toBe(scene({ ...wide(base), horizontal: true }));
  });
});
