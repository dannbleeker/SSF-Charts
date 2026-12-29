// @vitest-environment jsdom
/**
 * NO CONTROL THE PANE OFFERS IS DEAD, AND NO CONTROL IT HIDES WOULD HAVE WORKED.
 *
 * The panel built every option for every kind: 425 kind x control pairs of boxes whose
 * change left the chart exactly as it was (a Gridlines box on a pie, an Axis break on a
 * line, Column totals on a 100% chart). `CONTROL_KINDS` (options-panel.ts) now says which
 * kinds read each control. Two halves keep it honest:
 *
 *  1. Every control the panel SHOWS changes the drawn scene on the kind's sample, or on
 *     one of the data variants below. A control may need data to bite on, and that data
 *     is named here rather than assumed.
 *  2. Every control the panel HIDES changes nothing on any of those variants, so hiding
 *     it hides no working control.
 *
 * DATA VARIANTS (a control has to work on one of them, not on all):
 *  - sample: the kind's built-in sample.
 *  - rich: large fractional numbers, every decoration on, label content "value + %".
 *    Number formats need a number with something to format (a thousands separator needs
 *    thousands, a decimal count needs decimals) and a label that prints it.
 *  - two: every decoration on, plus a second copy of the first series. A series label
 *    and a difference arrow at a series need more than one series.
 *  - boxplot-grouped: rows named "Min | A" ... "Max | B": the group legend (series labels).
 *  - two (waterfall): a second series makes the bridge stacked, which is when it has a legend (series labels).
 *  - tilemap-glyph: two series drawn as a bar glyph in each tile: its series legend.
 *  - sunburst-flat: category names without "|": a single ring, which prints values.
 *  - radar-free: the rich radar without its sample's pinned 0-5 scale (the thousands
 *    separator prints on the axis ticks, which a pinned scale makes small whole numbers).
 *  - combo-clustered: a combo whose columns are clustered (only a clustered base takes a log scale).
 */
import { describe, expect, it } from "vitest";
import { installHost, makeSlide } from "./helpers/office-host";
import { buildChart } from "../src/core/chart";
import { CHART_KINDS, sampleConfig } from "../src/core/samples";
import { $, bootPane, optionLabel, sleep } from "./helpers/pane-boot";

type Cfg = any;
const KINDS = CHART_KINDS.map((k) => k.kind as string);
const clone = (c: Cfg): Cfg => JSON.parse(JSON.stringify(c));
const dataMax = (c: Cfg) =>
  Math.max(1, ...c.data.series.flatMap((s: any) => s.values.filter((v: any) => typeof v === "number")));
const withDecor = (c: Cfg, d: Record<string, unknown>): Cfg => ({ ...c, decorations: { ...c.decorations, ...d } });
const ALL_ON = {
  segmentLabels: true,
  seriesLabels: true,
  categoryAxis: true,
  valueAxis: true,
  gridlines: true,
  totals: true,
  grandTotal: true,
  connectors: true,
  hundredPercentNote: true,
};

function frac(cfg: Cfg): Cfg {
  const c = clone(cfg);
  c.data.series.forEach((s: any, si: number) => {
    s.values = s.values.map((v: any, vi: number) =>
      typeof v === "number" ? Math.round(v * 1234.5678 * (1 + ((si * 7 + vi * 3) % 5)) * 100) / 100 : v,
    );
  });
  return c;
}
const rich = (c: Cfg): Cfg => withDecor(frac(c), { ...ALL_ON, labelContent: ["value", "percent"] });
const two = (c: Cfg): Cfg => {
  const o = withDecor(c, ALL_ON);
  o.data = clone(o.data);
  o.data.series.push({ ...clone(o.data.series[0]), name: "Extra", color: undefined });
  return o;
};
const neg = (c: Cfg): Cfg => {
  const o = withDecor(c, ALL_ON);
  o.data = clone(o.data);
  o.data.series.forEach((s: any) => {
    s.values = s.values.map((v: any, i: number) => (typeof v === "number" && i % 3 === 1 ? -v : v));
  });
  return o;
};

/** The variants a kind is judged on, in the order they are tried. */
function variantsOf(kind: string): [string, Cfg][] {
  const base = sampleConfig(kind as any);
  const out: [string, Cfg][] = [
    ["sample", base],
    ["rich", rich(base)],
    ["two", two(base)],
  ];
  if (kind === "boxplot") {
    const g = clone(base);
    const rows = g.data.series;
    g.data.series = [
      ...rows.map((r: any) => ({ ...r, name: `${r.name} | A` })),
      ...rows.map((r: any) => ({ ...r, values: r.values.map((v: number) => v + 1), name: `${r.name} | B` })),
    ];
    out.push(["boxplot-grouped", rich(g)]);
  }
  if (kind === "tilemap") out.push(["tilemap-glyph", rich({ ...two(base), tilemap: { glyph: "bars" } })]);
  if (kind === "sunburst") {
    const f = clone(base);
    f.data.categories = f.data.categories.map((c: string, i: number) => `${c.split("|").pop()!.trim()} ${i}`);
    out.push(["sunburst-flat", rich(f)]);
  }
  if (kind === "radar") out.push(["radar-free", rich({ ...base, scale: undefined })]);
  if (kind === "combo")
    out.push(["combo-clustered", rich({ ...base, combo: { ...base.combo, columns: "clustered" } })]);
  return out;
}

// ---------------------------------------------------------------- half 1: what is shown

type El = HTMLInputElement | HTMLSelectElement;
const controls = (): El[] =>
  [...document.querySelectorAll<El>("#options input, #options select")].filter(
    (el) => el.type !== "button" && el.type !== "color" && !el.disabled,
  );
const fire = (el: Element, ev: string) => el.dispatchEvent(new Event(ev, { bubbles: true }));
const svg = () => $("preview").innerHTML;
let drawPreview: () => void;
const draw = () => drawPreview();

async function load(cfg: Cfg) {
  ($("json-io") as HTMLTextAreaElement).value = JSON.stringify(cfg);
  $("json-import").click();
  await sleep(40);
}

/** A name for a control that survives the panel being rebuilt. */
function idOf(el: El): string {
  const label = el.closest("label");
  const text = (label?.textContent ?? "").trim().replace(/\s+/g, " ").slice(0, 28);
  const sib = label ? [...label.querySelectorAll("input,select")] : [el];
  return `${text}#${sib.indexOf(el)}|${el.type}|${el.getAttribute("aria-label") ?? ""}|${el.getAttribute("data-number-key") ?? ""}`;
}
const find = (id: string) => controls().find((e) => idOf(e) === id);
const byKey = (key: string) => controls().find((e) => e.getAttribute("data-number-key") === key)!;

/** What to do to a control, each as a function over the live element; empty for the half of a pair judged through its partner. */
function mutationsOf(el: El, cfg: Cfg): (() => void)[] {
  const M = dataMax(cfg);
  const setTo = (id: string, v: string, ev: string) => () => {
    const e = find(id)!;
    e.value = v;
    fire(e, ev);
  };
  const id = idOf(el);
  if (el.type === "checkbox")
    return [
      () => {
        const e = find(id) as HTMLInputElement;
        e.checked = !e.checked;
        fire(e, "change");
      },
    ];
  if (el.tagName === "SELECT")
    return [...(el as HTMLSelectElement).options]
      .filter((o) => o.value !== el.value)
      .slice(0, 5)
      .map((o) => setTo(id, o.value, "change"));
  if (el.type === "number") return ["2", "99"].map((v) => setTo(id, v, "input"));
  const key = el.getAttribute("data-number-key");
  if (key === "scaleMin") return [setTo(id, String(-Math.round(M * 0.3)), "input")];
  if (key === "scaleMax") return [setTo(id, String(Math.round(M * 0.8)), "input")];
  if (key === "breakFrom") return [];
  if (key === "breakTo")
    return [
      () => {
        for (const [k, f] of [
          ["breakFrom", 0.3],
          ["breakTo", 0.6],
        ] as const) {
          const b = byKey(k);
          b.value = String(Math.round(M * f));
          fire(b, "input");
        }
      },
    ];
  if (el.hasAttribute("data-value-list")) return [setTo(id, String(Math.round(M * 0.5)), "input")];
  return ["ZZ", "1"].map((v) => setTo(id, v, "input"));
}

/** Put a control back after a mutation, and the partner box it needed ticked. */
function restore(id: string, was: string | boolean) {
  const e = find(id)!;
  if (e.type === "checkbox") (e as HTMLInputElement).checked = was as boolean;
  else e.value = was as string;
  fire(e, e.tagName === "SELECT" || e.type === "checkbox" ? "change" : "input");
}

/** Does any mutation of this control change the drawn preview? */
function bites(id: string, cfg: Cfg): boolean {
  const el = find(id)!;
  const partner = el.closest("label")?.querySelector<HTMLInputElement>("input[type=checkbox]");
  const needsPartner = !!partner && partner !== el;
  const was = el.type === "checkbox" ? (el as HTMLInputElement).checked : el.value;
  const partnerWas = partner?.checked;
  const breakFromWas = byKey("breakFrom")?.value ?? "";
  if (needsPartner && !partner!.checked) {
    partner!.checked = true;
    fire(partner!, "change");
  }
  let alive = false;
  for (const mutate of mutationsOf(el, cfg)) {
    draw();
    const before = svg();
    mutate();
    draw();
    alive = svg() !== before;
    restore(id, was);
    if (el.getAttribute("data-number-key") === "breakTo") {
      const from = byKey("breakFrom");
      from.value = breakFromWas;
      fire(from, "input");
    }
    if (alive) break;
  }
  if (needsPartner && partnerWas === false) {
    const p = find(id)!.closest("label")!.querySelector<HTMLInputElement>("input[type=checkbox]")!;
    p.checked = false;
    fire(p, "change");
  }
  return alive;
}

describe("every control the pane shows changes the chart on the kind's sample or a named variant", () => {
  it("shows no dead control on any of the 25 kinds", async () => {
    installHost([makeSlide("s1")]);
    await bootPane();
    drawPreview = (await import("../src/taskpane/preview")).drawPreview;
    const dead: string[] = [];
    for (const kind of KINDS) {
      let pending: string[] | undefined;
      for (const [name, cfg] of variantsOf(kind)) {
        await load(cfg);
        draw();
        const ids = pending ?? controls().map(idOf);
        pending = ids.filter((id) => find(id) && mutationsOf(find(id)!, cfg).length && !bites(id, cfg));
        if (!pending.length) break;
        if (name === variantsOf(kind).at(-1)![0]) dead.push(...pending.map((id) => `${kind}: ${id.split("|")[0]}`));
      }
    }
    expect(dead).toEqual([]);
  }, 60_000);

  it("offers the controls the table lists, in the panel", async () => {
    installHost([makeSlide("s1")]);
    await bootPane();
    await load(sampleConfig("scatter"));
    expect(optionLabel("Gridlines"), "scatter draws no gridlines the box could move").toBeUndefined();
    expect(optionLabel("Segment labels")).toBeDefined();
    await load(sampleConfig("clustered"));
    expect(optionLabel("Gridlines")).toBeDefined();
    expect(optionLabel("Axis break")).toBeDefined();
    await load(sampleConfig("stacked100"));
    expect(optionLabel("Axis break")).toBeUndefined();
    expect(optionLabel("Grand total")).toBeUndefined();
  }, 30_000);
});

// ---------------------------------------------------------------- half 2: what is hidden

const nf = (k: string, v: unknown) => (c: Cfg) => ({ ...c, numberFormat: { ...c.numberFormat, [k]: v } });
const top = (k: string, v: unknown | ((c: Cfg) => unknown)) => (c: Cfg) => {
  const o = { ...c };
  const val = typeof v === "function" ? (v as (c: Cfg) => unknown)(c) : v;
  if (val === undefined) delete o[k];
  else o[k] = val;
  return o;
};
const dec = (k: string, v: unknown) => (c: Cfg) => {
  const o = { ...c, decorations: { ...c.decorations } };
  if (v === undefined) delete o.decorations[k];
  else o.decorations[k] = v;
  return o;
};
const lastCat = (c: Cfg) => Math.max(1, c.data.categories.length - 1);
const share = (c: Cfg, f: number) => Math.round(dataMax(c) * f);

/** Per control: two or more ways to set it. A hidden control must leave the scene the same under all of them. */
const SETTINGS: Record<string, ((c: Cfg) => Cfg)[]> = {
  segmentLabels: [dec("segmentLabels", true), dec("segmentLabels", false)],
  seriesLabels: [dec("seriesLabels", true), dec("seriesLabels", false)],
  totals: [dec("totals", true), dec("totals", false)],
  grandTotal: [dec("grandTotal", true), dec("grandTotal", false)],
  categoryAxis: [dec("categoryAxis", true), dec("categoryAxis", false)],
  valueAxis: [dec("valueAxis", true), dec("valueAxis", false)],
  datamarkAxis: [dec("valueAxis", "datamarks"), dec("valueAxis", false)],
  gridlines: [dec("gridlines", true), dec("gridlines", false)],
  connectors: [dec("connectors", true), dec("connectors", false)],
  hundredPercentNote: [dec("hundredPercentNote", true), dec("hundredPercentNote", false)],
  horizontal: [top("horizontal", true), top("horizontal", undefined)],
  grouping: [nf("grouping", false), nf("grouping", undefined)],
  decimals: [nf("decimals", 0), nf("decimals", 2), nf("decimals", undefined)],
  suffix: [nf("suffix", "ZZ"), nf("suffix", undefined)],
  cagr: [(c) => dec("cagr", { from: 0, to: lastCat(c) })(c), dec("cagr", undefined)],
  difference: [(c) => dec("difference", { from: 0, to: lastCat(c) })(c), dec("difference", undefined)],
  differenceSeries: [
    (c) => dec("difference", { from: 0, to: lastCat(c), series: 0 })(c),
    (c) => dec("difference", { from: 0, to: lastCat(c) })(c),
  ],
  valueLines: [
    dec("valueLines", [{ mode: "mean" }]),
    (c) => dec("valueLines", [{ mode: "value", value: share(c, 0.5) }])(c),
    dec("valueLines", undefined),
  ],
  segmentOrder: [top("segmentOrder", "reverse"), top("segmentOrder", "ascending"), top("segmentOrder", undefined)],
  scale: [
    top("scale", (c: Cfg) => ({ max: share(c, 0.8) })),
    top("scale", (c: Cfg) => ({ min: -share(c, 0.3), max: share(c, 2) })),
    top("scale", undefined),
  ],
  axisBreak: [
    top("axisBreak", (c: Cfg) => ({ from: share(c, 0.3), to: share(c, 0.6) })),
    top("axisBreak", (c: Cfg) => ({ from: share(c, 0.1), to: share(c, 0.4) })),
    top("axisBreak", undefined),
  ],
  axisTitle: [top("valueAxisTitle", "ZZ"), top("valueAxisTitle", undefined)],
  logScale: [top("logScale", true), top("logScale", undefined)],
  palette: [
    (c) => ({ ...c, style: { ...c.style, palette: ["#111111", "#222222", "#333333", "#444444", "#555555"] } }),
    (c) => ({ ...c, style: { ...c.style, palette: undefined } }),
  ],
};

const sceneOf = (cfg: Cfg): string => {
  try {
    return JSON.stringify(buildChart(cfg));
  } catch (e) {
    return `ERR ${String(e)}`;
  }
};

describe("a control the pane hides would have done nothing", () => {
  it("every hidden kind x control pair leaves the scene as it was, on every variant", async () => {
    installHost([makeSlide("s1")]);
    await bootPane();
    const { CONTROL_KINDS } = await import("../src/taskpane/options-panel");
    const alive: string[] = [];
    let hidden = 0;
    expect(Object.keys(CONTROL_KINDS).sort(), "every control has a way to be set here").toEqual(
      Object.keys(SETTINGS).sort(),
    );
    for (const kind of KINDS) {
      const variants = [...variantsOf(kind), ["neg", neg(sampleConfig(kind as any))] as [string, Cfg]];
      for (const [control, setters] of Object.entries(SETTINGS)) {
        if (CONTROL_KINDS[control as keyof typeof CONTROL_KINDS].includes(kind)) continue;
        hidden++;
        for (const [vname, cfg] of variants) {
          if (new Set(setters.map((set) => sceneOf(set(cfg)))).size > 1) {
            alive.push(`${kind}/${control} on ${vname}`);
            break;
          }
        }
      }
    }
    expect(hidden, "the table hides a substantial share of the pairs").toBeGreaterThan(250);
    expect(alive, "controls hidden although they change the chart").toEqual([]);
  }, 60_000);
});

it("the Value axis box prints numbers on every kind that has it, and not only an empty gutter", async () => {
  await bootPane();
  const { CONTROL_KINDS } = await import("../src/taskpane/options-panel");
  for (const kind of CONTROL_KINDS.datamarkAxis) {
    const marked = buildChart(withDecor(sampleConfig(kind as any), { valueAxis: "datamarks" })).nodes;
    expect(
      marked.some((n) => n.name === "datamark"),
      `dashes on a ${kind}`,
    ).toBe(true);
  }
  for (const kind of CONTROL_KINDS.valueAxis) {
    const nodes = buildChart(withDecor(sampleConfig(kind as any), { valueAxis: true })).nodes;
    expect(
      nodes.some((n) => n.kind === "text" && /^(?:value-axis$|tick-)/.test(n.name ?? "")),
      kind,
    ).toBe(true);
  }
});
