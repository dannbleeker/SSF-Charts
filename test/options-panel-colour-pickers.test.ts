// @vitest-environment jsdom
/**
 * EVERY COLOUR PICKER THE PANE LISTS COLOURS EXACTLY WHAT ITS CAPTION NAMES.
 *
 * The panel listed one picker per datasheet row on every kind, and fourteen kinds
 * never colour a series (docs/MANUAL.md, "Not drawn by"): the pickers were dead. The
 * violin listed its ten sample rows, and the first recoloured EVERY violin; the box
 * plot colours from one row and its other four pickers did nothing. `colourItems`
 * (taskpane/colour-items.ts) lists what each kind colours, and these tests hold it to
 * three things: a listed picker changes the scene, a pick of the colour a picker
 * already shows changes nothing, and a picker changes only its own item.
 */
import { describe, expect, it } from "vitest";
import { installHost, makeSlide } from "./helpers/office-host";
import { buildChart } from "../src/core/chart";
import { PALETTES } from "../src/core/style";
import { CHART_KINDS, sampleConfig } from "../src/core/samples";

const DEFAULT_PALETTE = PALETTES.Default;
import { $, bootPane, sleep } from "./helpers/pane-boot";

type Cfg = any;
const KINDS = CHART_KINDS.map((k) => k.kind as string);
const clone = (c: Cfg): Cfg => JSON.parse(JSON.stringify(c));
const NONE = [
  "scatter",
  "bubble",
  "gantt",
  "pie",
  "doughnut",
  "heatmap",
  "cascade",
  "funnel",
  "waffle",
  "treemap",
  "sunburst",
  "candlestick",
];

const pickers = () => [...document.querySelectorAll<HTMLInputElement>("#options .series-colors input[type=color]")];
const caption = (p: HTMLInputElement) => (p.parentElement?.textContent ?? "").trim();
const svg = () => $("preview").innerHTML;
let drawPreview: () => void;

async function load(cfg: Cfg) {
  ($("json-io") as HTMLTextAreaElement).value = JSON.stringify(cfg);
  $("json-import").click();
  await sleep(40);
  drawPreview();
}
const pick = (p: HTMLInputElement, value: string) => {
  p.value = value;
  p.dispatchEvent(new Event("input", { bubbles: true }));
  drawPreview();
};
/** The element the scene draws for a node name, or "" when it draws none. */
const nodeOf = (name: string) => svg().match(new RegExp(`<[^>]*data-name="${name}"[^>]*>`))?.[0] ?? "";

/** The kind's sample, and the same with a second series (a series picker per series, not one). */
function variants(kind: string): [string, Cfg][] {
  const base = sampleConfig(kind as any);
  const more = clone(base);
  more.data.series.push({ ...clone(base.data.series[0]), name: "Extra", color: undefined });
  const out: [string, Cfg][] = [
    ["sample", base],
    ["two", more],
  ];
  if (kind === "radar") {
    // Radial bars: ONE series is coloured by category (a picker per bar), several by series.
    const bars = (c: Cfg): Cfg => ({ ...c, radar: { ...c.radar, bars: true } });
    const one = clone(base);
    one.data.series = one.data.series.slice(0, 1);
    out.push(["bars-one", bars(one)], ["bars-two", bars(more)]);
  }
  if (kind === "butterfly") {
    const stacked = clone(more);
    stacked.data.series.push({ ...clone(base.data.series[1]), name: "Extra 2", color: undefined });
    out.push(["split", { ...stacked, butterfly: { split: 2 } }]);
  }
  if (kind === "boxplot") {
    const g = clone(base);
    const rows = g.data.series;
    g.data.series = [
      ...rows.map((r: any) => ({ ...r, name: `${r.name} | A` })),
      ...rows.map((r: any) => ({ ...r, values: r.values.map((v: number) => v + 1), name: `${r.name} | B` })),
    ];
    out.push(["grouped", g]);
  }
  return out;
}

describe("the colour pickers the pane lists", () => {
  it("each colours something, and a pick of the colour it already shows changes nothing", async () => {
    installHost([makeSlide("s1")]);
    await bootPane();
    drawPreview = (await import("../src/taskpane/preview")).drawPreview;
    const dead: string[] = [];
    const moved: string[] = [];
    for (const kind of KINDS) {
      for (const [name, cfg] of variants(kind)) {
        await load(cfg);
        for (let i = 0; i < pickers().length; i++) {
          const p = pickers()[i];
          const shown = p.value;
          const label = `${kind}/${name}/${caption(p)}`;
          let before = svg();
          pick(p, shown);
          if (svg() !== before) moved.push(label);
          before = svg();
          pick(p, "#123456");
          if (svg() === before) dead.push(label);
          pick(p, shown);
        }
      }
    }
    expect(dead, "pickers whose colour is not drawn").toEqual([]);
    expect(moved, "pickers that moved the chart when set to the colour they show").toEqual([]);
  }, 60_000);

  it("lists one for every series the legend names", async () => {
    installHost([makeSlide("s1")]);
    await bootPane();
    drawPreview = (await import("../src/taskpane/preview")).drawPreview;
    const missing: string[] = [];
    let named = 0;
    for (const kind of KINDS.filter((k) => !NONE.includes(k) && k !== "violin" && k !== "boxplot"))
      for (const [name, cfg] of variants(kind)) {
        await load({ ...cfg, width: 960, height: 540, decorations: { ...cfg.decorations, seriesLabels: true } });
        const listed = pickers().map(caption);
        const drawn = [...svg().matchAll(/data-name="(?:legend|series-label)-?(\d+)"/g)].map((m) => +m[1]);
        named += drawn.length;
        for (const i of new Set(drawn)) if (!listed[i]) missing.push(`${kind}/${name}/${i}`);
      }
    expect(named).toBeGreaterThan(20);
    expect(missing).toEqual([]);
  }, 60_000);

  it("lists none on the kinds that do not colour by series", async () => {
    installHost([makeSlide("s1")]);
    await bootPane();
    drawPreview = (await import("../src/taskpane/preview")).drawPreview;
    const listed: string[] = [];
    for (const kind of NONE) {
      await load(sampleConfig(kind as any));
      if (pickers().length) listed.push(kind);
    }
    expect(listed).toEqual([]);
  }, 30_000);
});

describe("the violin and the box plot list what they colour", () => {
  it("a violin has one picker per violin, and each recolours that violin alone", async () => {
    installHost([makeSlide("s1")]);
    await bootPane();
    drawPreview = (await import("../src/taskpane/preview")).drawPreview;
    const cfg = sampleConfig("violin");
    await load(cfg);
    expect(pickers().map(caption)).toEqual(cfg.data.categories);
    const before = cfg.data.categories.map((_: string, c: number) => nodeOf(`violin-${c}`));
    pick(pickers()[1], "#123456");
    const after = cfg.data.categories.map((_: string, c: number) => nodeOf(`violin-${c}`));
    expect(after[1]).not.toBe(before[1]);
    expect(after[1]).toContain("123456");
    expect(after[0]).toBe(before[0]);
    expect(after[2]).toBe(before[2]);
  }, 30_000);

  it("a box plot has one picker per box, or per group when it is grouped", async () => {
    installHost([makeSlide("s1")]);
    await bootPane();
    drawPreview = (await import("../src/taskpane/preview")).drawPreview;
    const cfg = sampleConfig("boxplot");
    await load(cfg);
    expect(pickers().map(caption)).toEqual(cfg.data.categories);
    const before = svg();
    pick(pickers()[2], "#123456");
    expect(svg()).not.toBe(before);
    const grouped = variants("boxplot").find(([n]) => n === "grouped")![1];
    await load(grouped);
    expect(pickers().map(caption)).toEqual(["A", "B"]);
    const groupBefore = svg();
    pick(pickers()[1], "#123456");
    expect(svg()).not.toBe(groupBefore);
  }, 30_000);
});

describe("a grouped box plot takes a group's colour from its rows", () => {
  const grouped = () => variants("boxplot").find(([n]) => n === "grouped")![1];
  it("keeps the palette's colour for a group no row colours, and uses a row's colour when one has it", () => {
    const plain = JSON.stringify(buildChart(grouped()));
    const palette = DEFAULT_PALETTE;
    expect(plain).toContain(palette[0]);
    expect(plain).toContain(palette[1]);
    const cfg = grouped();
    cfg.data.series[cfg.data.series.length - 1].color = "#123456"; // a row of group B
    const coloured = JSON.stringify(buildChart(cfg));
    expect(coloured).toContain("#123456");
    // Group A is untouched: its boxes are still the palette's first colour.
    expect(coloured).toContain(palette[0]);
  });
});
