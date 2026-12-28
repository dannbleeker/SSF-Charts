// @vitest-environment jsdom
import { afterAll, describe, expect, it } from "vitest";
import { valueExtent, buildChart } from "../src/core/chart";
import type { ChartConfig } from "../src/core/types";
import { currentConfig, state, stateFromConfig } from "../src/taskpane/pane-state";
import { rescaleCharts, sameScaleNote } from "../src/taskpane/same-scale";
import { bootPane, sleep, $ } from "./helpers/pane-boot";
import { installHost, makeSlide } from "./helpers/office-host";

/**
 * Same scale wrote the largest data extent over every chart's Axis scale max, so a score chart pinned
 * at 100 (data 60 and 70) beside a chart with data to 80 ended at 80 and lost its 100. The minimum
 * already kept a bound the user set; the maximum now does, with the same memory (`autoMax`) of what
 * Same scale wrote itself.
 */
const chart = (
  values: number[],
  scale?: ChartConfig["scale"],
  kind: ChartConfig["kind"] = "clustered",
  extra: Partial<ChartConfig> = {},
): ChartConfig => ({
  kind,
  width: 480,
  height: 320,
  scale,
  title: `T${values.join("-")}`,
  data: { categories: values.map((_, i) => `C${i}`), series: [{ name: "S", values }] },
  ...extra,
});
const parsed = (cfgs: ChartConfig[]) =>
  cfgs.map((cfg, i) => ({
    target: { slideId: `s${i}`, shapeId: `a${i}`, left: 0, top: 0 },
    cfg,
    extent: valueExtent(cfg)!,
  }));
const run = (cfgs: ChartConfig[]) => rescaleCharts(parsed(cfgs));
const scalesAfter = (cfgs: ChartConfig[]) =>
  run(cfgs).rescaled.map((r) => r.cfg.scale as Record<string, number | undefined>);
/** What the slide stores: the tag is JSON, so the scale goes through a round trip. */
const stored = (s: unknown) => JSON.parse(JSON.stringify(s)) as ChartConfig["scale"];

afterAll(async () => {
  await sleep(200);
});

describe("Same scale and a maximum the user set", () => {
  it("keeps a set maximum of 100 when the data reach only 80", () => {
    const [a, b] = scalesAfter([chart([60, 70], { max: 100 }), chart([80, 50])]);
    expect(a.max).toBe(100);
    expect(b.max).toBe(100);
  });
  it("the shared maximum is the largest of every set maximum and every extent", () => {
    const [a, b, c] = scalesAfter([chart([60, 70], { max: 100 }), chart([80, 50], { max: 120 }), chart([5, 150])]);
    expect([a.max, b.max, c.max]).toEqual([150, 150, 150]);
    const [d, e] = scalesAfter([chart([60, 70], { max: 100 }), chart([80, 50], { max: 120 })]);
    expect([d.max, e.max]).toEqual([120, 120]);
  });
  it("ends on a round number with a logarithmic chart in the set, whichever chart is the highest", () => {
    const log = (v: number[]) => chart(v, undefined, "clustered", { logScale: true });
    expect(scalesAfter([log([1, 50]), chart([3, 97])]).map((s) => s.max)).toEqual([100, 100]);
    expect(scalesAfter([log([1, 97]), chart([3, 50])]).map((s) => s.max)).toEqual([100, 100]);
  });
  it("a set maximum below the data does not hold the axis down", () => {
    const [a, b] = scalesAfter([chart([60, 70], { max: 50 }), chart([80, 50])]);
    expect([a.max, b.max]).toEqual([80, 80]);
    expect(run([chart([60, 70], { max: 50 }), chart([80, 50])]).heldMax).toEqual([]);
  });
  it("names the chart whose maximum decided the axis, and only then", () => {
    expect(run([chart([60, 70], { max: 100 }), chart([80, 50])]).heldMax).toEqual(["T60-70"]);
    expect(run([chart([60, 70]), chart([80, 50])]).heldMax).toEqual([]);
    expect(run([chart([60, 70], { max: 100 }), chart([80, 150])]).heldMax).toEqual([]);
  });
  it("marks the maximum it wrote on the charts that did not set it, so it follows the data next time", () => {
    const [a, b] = scalesAfter([chart([60, 70], { max: 100 }), chart([80, 50])]);
    expect(a.autoMax, "the user's own chart keeps its maximum as theirs").toBeUndefined();
    expect(b.autoMax).toBe(100);
    // The user clears chart A's Axis scale max: the maximum Same scale put on B follows the data again.
    const [c, d] = scalesAfter([chart([60, 70], undefined), chart([80, 50], stored(b))]);
    expect([c.max, d.max]).toEqual([80, 80]);
    expect(d.autoMax).toBe(80);
  });
  it("without a held maximum, the maximum is the round number past the data, and follows them down", () => {
    const first = scalesAfter([chart([10, 20]), chart([5, 120])]);
    expect(first.map((s) => s.max)).toEqual([150, 150]);
    expect(first.map((s) => s.autoMax)).toEqual([150, 150]);
    const second = scalesAfter([chart([10, 20], stored(first[0])), chart([5, 90], stored(first[1]))]);
    expect(second.map((s) => s.max)).toEqual([100, 100]);
  });
  it("a maximum an older build wrote carries no mark and is kept, and the note names the chart", () => {
    const r = run([chart([10, 20], { max: 120 }), chart([5, 90], { max: 120 })]);
    expect(r.rescaled.map((c) => (c.cfg.scale as { max: number }).max)).toEqual([120, 120]);
    expect(r.heldMax).toEqual(["T10-20", "T5-90"]);
  });
  it("covers horizontal charts, percent charts and stacked charts", () => {
    const horiz = scalesAfter([chart([60, 70], { max: 100 }, "clustered", { horizontal: true }), chart([80, 50])]);
    expect(horiz.map((s) => s.max)).toEqual([100, 100]);
    const pct = scalesAfter([
      chart([30, 40], { max: 100 }, "clustered", { numberFormat: { suffix: "%" } }),
      chart([60, 55], undefined, "line", { numberFormat: { suffix: "%" } }),
    ]);
    expect(pct.map((s) => s.max)).toEqual([100, 100]);
    const stack = scalesAfter([chart([30, 40], { max: 200 }, "stacked"), chart([80, 50], undefined, "stacked")]);
    expect(stack.map((s) => s.max)).toEqual([200, 200]);
  });
  it("a 100% stacked chart has no value extent and stays outside Same scale, as before", () => {
    expect(valueExtent(chart([30, 40], { max: 100 }, "stacked100"))).toBeNull();
  });
  it("the mark survives the pane's own load and save while the box is untouched, and goes when it is typed over", () => {
    const first = scalesAfter([chart([10, 20], { max: 100 }), chart([80, 50])]);
    Object.assign(state, stateFromConfig(chart([80, 50], stored(first[1]))));
    expect((currentConfig().scale as { autoMax?: number }).autoMax).toBe(100);
    state.scaleMax = "90";
    expect((currentConfig().scale as { autoMax?: number }).autoMax).toBeUndefined();
    state.scaleMax = "100";
    expect(
      (currentConfig().scale as { autoMax?: number }).autoMax,
      "typing the same number is typing it: still Same scale's, by value",
    ).toBe(100);
  });
  it("the note composes the sentence without turning the note red", () => {
    const n = sameScaleNote({ base: "Same scale applied to 2 charts (max 100).", held: "HELD" });
    expect(n.text).toBe("Same scale applied to 2 charts (max 100). HELD");
    expect(n.status).toBe("ok");
  });
});

describe("the pane's note after Same scale", () => {
  it("says which chart's maximum decided the axis, and how to let the data decide", async () => {
    const slides = [makeSlide("s1"), makeSlide("s2")];
    installHost(slides);
    const renderer = await import("../src/render/powerpoint");
    for (const [i, cfg] of [chart([60, 70], { max: 100 }), chart([80, 50])].entries()) {
      await renderer.insertSceneIntoSlide(buildChart(cfg), { tagData: JSON.stringify(cfg), slideId: `s${i + 1}` });
    }
    await bootPane();
    $("same-scale").click();
    const note = () => document.getElementById("host-note")?.textContent ?? "";
    for (let i = 0; i < 200 && !/Same scale applied|could not|Failed/i.test(note()); i++) await sleep(25);
    expect(note()).toMatch(/Same scale applied to 2 charts \(max 100\)/);
    expect(note()).toContain("T60-70");
    expect(note()).toMatch(/Axis scale max/);
    expect(note()).toMatch(/clear/);
  });
  it("control: charts with no set maximum get no new words", async () => {
    const slides = [makeSlide("s1"), makeSlide("s2")];
    installHost(slides);
    const renderer = await import("../src/render/powerpoint");
    for (const [i, cfg] of [chart([60, 70]), chart([80, 50])].entries()) {
      await renderer.insertSceneIntoSlide(buildChart(cfg), { tagData: JSON.stringify(cfg), slideId: `s${i + 1}` });
    }
    await bootPane();
    $("same-scale").click();
    const note = () => document.getElementById("host-note")?.textContent ?? "";
    for (let i = 0; i < 200 && !/Same scale applied|could not|Failed/i.test(note()); i++) await sleep(25);
    expect(note()).toBe("Same scale applied to 2 charts (max 80).");
  });
});

describe("a table of sparklines that an older Same scale pinned", () => {
  const table = (scale?: unknown) =>
    chart([10, 20, 15], stored(scale ?? null) ?? undefined, "line", {
      multiples: { columns: 1 },
      decorations: { sparkline: true },
      data: {
        categories: ["a", "b"],
        series: [
          { name: "A", values: [10, 20] },
          { name: "B", values: [3, 4] },
        ],
      },
    });
  it("comes into the pane without that scale, which it is not drawn with", () => {
    Object.assign(state, stateFromConfig(table({ min: 0, max: 120, autoMin: 0, autoMax: 120 })));
    expect([state.scaleMin, state.scaleMax]).toEqual(["", ""]);
    expect(currentConfig().scale).toBeUndefined();
  });
  it("is let go of when a pinned sparkline gets a second row and becomes a table", async () => {
    installHost([makeSlide("s1")]);
    await bootPane();
    const { drawPreview } = await import("../src/taskpane/preview");
    const pane = await import("../src/taskpane/pane-state");
    const one = table({ min: 0, max: 120, autoMin: 0, autoMax: 120 });
    one.data.series.pop();
    Object.assign(pane.state, pane.stateFromConfig(one));
    drawPreview();
    expect(pane.state.scaleMax).toBe("120");
    pane.state.sheet.cells.push(["B", "3", "4"]);
    drawPreview();
    expect([pane.state.scaleMin, pane.state.scaleMax]).toEqual(["", ""]);
    expect(pane.currentConfig().scale).toBeUndefined();
    // The row goes away again (undone, or it was a target row half typed): the pin is back.
    pane.state.sheet.cells.pop();
    drawPreview();
    expect(pane.currentConfig().scale).toEqual({ min: 0, max: 120, autoMin: 0, autoMax: 120 });
    // But not over a scale the user set meanwhile, nor after it.
    pane.state.sheet.cells.push(["B", "3", "4"]);
    drawPreview();
    pane.state.scaleMax = "50";
    drawPreview();
    pane.state.scaleMax = "";
    pane.state.sheet.cells.pop();
    drawPreview();
    expect(pane.currentConfig().scale).toBeUndefined();
  });
  it("comes back into its box spelled in the chart's locale, so typing on does not turn 1,234 into 1234", async () => {
    installHost([makeSlide("s1")]);
    await bootPane();
    const { applyConfig } = await import("../src/taskpane/apply-config");
    const { drawPreview } = await import("../src/taskpane/preview");
    const pane = await import("../src/taskpane/pane-state");
    const one = table({ min: 0, max: 1.234, autoMin: 0, autoMax: 1.234 });
    one.data.series.pop();
    applyConfig({ ...one, numberFormat: { locale: "da-DK" } } as ChartConfig, null);
    const box = () => document.querySelector<HTMLInputElement>('input[data-number-key="scaleMax"]')!;
    expect(box().value).toBe("1,234");
    pane.state.sheet.cells.push(["B", "3", "4"]);
    drawPreview();
    expect(box().value).toBe("");
    pane.state.sheet.cells.pop();
    drawPreview();
    expect(box().value).toBe("1,234");
  });
  it("is not given to the next chart the pane opens", async () => {
    installHost([makeSlide("s1")]);
    await bootPane();
    const { drawPreview } = await import("../src/taskpane/preview");
    const { applyConfig } = await import("../src/taskpane/apply-config");
    const pane = await import("../src/taskpane/pane-state");
    const one = table({ min: 0, max: 120, autoMin: 0, autoMax: 120 });
    one.data.series.pop();
    applyConfig(one, null);
    pane.state.sheet.cells.push(["B", "3", "4"]);
    drawPreview();
    expect(pane.state.tablePin).toBeDefined();
    applyConfig(chart([10, 20, 15], undefined, "clustered"), null);
    drawPreview();
    expect(pane.currentConfig().scale).toBeUndefined();
  });
  it("CONTROL: a scale the user typed stays", () => {
    Object.assign(state, stateFromConfig(table({ min: 0, max: 120 })));
    expect([state.scaleMin, state.scaleMax]).toEqual(["0", "120"]);
  });
});
