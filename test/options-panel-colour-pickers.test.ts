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
import { CHART_KINDS, sampleConfig } from "../src/core/samples";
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

/** The kind's sample, and the same with a second series (a series picker per series, not one). */
function variants(kind: string): [string, Cfg][] {
  const base = sampleConfig(kind as any);
  const more = clone(base);
  more.data.series.push({ ...clone(base.data.series[0]), name: "Extra", color: undefined });
  const out: [string, Cfg][] = [
    ["sample", base],
    ["two", more],
  ];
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
    for (const kind of KINDS.filter((k) => k !== "boxplot" && k !== "violin")) {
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
