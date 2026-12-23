import { describe, expect, it } from "vitest";
import { buildChart, DEFAULT_SIZE } from "../src/core/chart";
import { sampleConfig } from "../src/core/samples";
import { isUpdatableKind, planSceneUpdate, sceneFingerprint } from "../src/core/scene-diff";
import type { RectNode, Scene, SceneNode, TextNode } from "../src/core/scene";
import type { ChartConfig } from "../src/core/types";

// Typed as the concrete node, not the union: several tests below build a
// variant by spreading one of these and overriding a field, and a union cannot
// be narrowed by a spread — TypeScript reads `{...text("t"), fontSize: 14}` as a
// RectNode with a stray `fontSize`.
const rect = (name: string, x = 0, fill = "#123456"): RectNode => ({
  kind: "rect",
  x,
  y: 0,
  w: 10,
  h: 10,
  fill,
  name,
});
const text = (name: string, s = "hello"): TextNode => ({
  kind: "text",
  x: 0,
  y: 0,
  w: 40,
  h: 10,
  text: s,
  fontSize: 10,
  color: "#000000",
  align: "center",
  valign: "middle",
  name,
});
const scene = (nodes: SceneNode[]): Scene => ({ width: 480, height: 270, nodes });

describe("what a redraw would have been for", () => {
  it("finds the one node a retitle changes", () => {
    const cfg = { ...sampleConfig("clustered"), ...DEFAULT_SIZE } as ChartConfig;
    const plan = planSceneUpdate(buildChart(cfg), buildChart({ ...cfg, title: "Something else" }));
    expect(plan, "a retitle was ruled unsafe to apply").not.toBeNull();
    expect(plan!.changed, "a retitle touched more than the title").toHaveLength(1);
  });

  it("finds the two a single data point changes", () => {
    const cfg = { ...sampleConfig("clustered"), ...DEFAULT_SIZE } as ChartConfig;
    const edited = structuredClone(cfg);
    edited.data!.series[0].values[0] = 7;
    const plan = planSceneUpdate(buildChart(cfg), buildChart(edited));
    expect(plan).not.toBeNull();
    // The bar and its value label. Anything more means the layout moved
    // something this diff is quietly rewriting on every edit.
    expect(plan!.changed).toHaveLength(2);
  });

  it("reports NO changes when the config round-trips without moving anything", () => {
    // A real answer, and not the same as "cannot be done": the caller should
    // write the new config tag and touch no shapes at all.
    const cfg = { ...sampleConfig("clustered"), ...DEFAULT_SIZE } as ChartConfig;
    const plan = planSceneUpdate(buildChart(cfg), buildChart(structuredClone(cfg)));
    expect(plan).toEqual({ changed: [], parts: [] });
  });
});

describe("when an in-place update must not be attempted", () => {
  it("refuses a chart that changed size", () => {
    // Re-laid-out: every node moves, and the shapes' own box no longer matches
    // the scene's.
    const a = scene([rect("seg-0-0")]);
    expect(planSceneUpdate(a, { ...a, width: 600 })).toBeNull();
    expect(planSceneUpdate(a, { ...a, height: 400 })).toBeNull();
  });

  it("refuses a node count that moved in either direction", () => {
    expect(planSceneUpdate(scene([rect("a")]), scene([rect("a"), rect("b")]))).toBeNull();
    expect(planSceneUpdate(scene([rect("a"), rect("b")]), scene([rect("a")]))).toBeNull();
  });

  it("refuses a reorder even when the same nodes are present", () => {
    // The shape is found POSITIONALLY — anchor is node 0, the parts tag lists
    // the rest in drawing order — so an index meaning a different node in the
    // two scenes writes a bar's geometry onto a label.
    const a = scene([rect("seg-0-0"), text("label-0-0")]);
    const b = scene([text("label-0-0"), rect("seg-0-0")]);
    expect(planSceneUpdate(a, b)).toBeNull();
  });

  it("refuses a renamed node at the same index", () => {
    expect(planSceneUpdate(scene([rect("seg-0-0")]), scene([rect("seg-9-9")]))).toBeNull();
  });

  it("refuses when a CHANGED node has no writable geometry", () => {
    // A wedge is a fan of rotated triangles and an arrowhead is a triangle
    // rotated about a computed box: changing the numbers that produced them
    // means producing them again, and Office.js has no freeform path to edit.
    const wedge = (r: number): SceneNode => ({
      kind: "wedge",
      cx: 50,
      cy: 50,
      r,
      innerR: 0,
      startAngle: 0,
      endAngle: 1,
      fill: "#abcdef",
      name: "slice-0",
    });
    expect(planSceneUpdate(scene([wedge(20)]), scene([wedge(30)]))).toBeNull();
  });

  it("allows an UNCHANGED node of a kind it could never update", () => {
    // It stays exactly where it is, so nothing has to be written to it. Ruling
    // the chart out on its mere presence would disable the fast path for every
    // pie, radar and gauge in the deck.
    const wedge: SceneNode = {
      kind: "wedge",
      cx: 50,
      cy: 50,
      r: 20,
      innerR: 0,
      startAngle: 0,
      endAngle: 1,
      fill: "#abcdef",
      name: "slice-0",
    };
    const plan = planSceneUpdate(scene([wedge, text("title")]), scene([wedge, text("title", "new")]));
    // Only the STRING differs, so only the string is named — the wedge is
    // untouched and the text box keeps its geometry, font and alignment.
    expect(plan).toEqual({ changed: [1], parts: [["text"]] });
  });

  it("refuses a changed node that carries no name", () => {
    const unnamed = (fill: string): SceneNode => ({ kind: "rect", x: 0, y: 0, w: 5, h: 5, fill });
    expect(planSceneUpdate(scene([unnamed("#111111")]), scene([unnamed("#222222")]))).toBeNull();
  });

  it("knows which kinds it can write to", () => {
    // A line and an arrowhead joined on 2026-12-23: on the slide each is one shape with a
    // box and a rotation, all writable (PowerPointApi 1.10). The rest stay a redraw.
    for (const k of ["rect", "text", "line", "arrowhead"] as const)
      expect(isUpdatableKind(k), `${k} is no longer writable in place`).toBe(true);
    for (const k of ["wedge", "polygon", "chevron", "symbol", "ellipse"] as const)
      expect(isUpdatableKind(k), `${k} claims to be writable in place`).toBe(false);
  });
});

describe("the fingerprint that decides whether the old scene is the drawn one", () => {
  it("changes when any node does", () => {
    const a = scene([rect("seg-0-0"), text("title")]);
    expect(sceneFingerprint(a)).toBe(sceneFingerprint(scene([rect("seg-0-0"), text("title")])));
    expect(sceneFingerprint(a)).not.toBe(sceneFingerprint(scene([rect("seg-0-0", 1), text("title")])));
    expect(sceneFingerprint(a)).not.toBe(sceneFingerprint(scene([rect("seg-0-0"), text("title", "x")])));
  });

  it("changes when the frame does, even with identical nodes", () => {
    const a = scene([rect("seg-0-0")]);
    expect(sceneFingerprint(a)).not.toBe(sceneFingerprint({ ...a, width: 600 }));
  });

  it("is a short string on every sample chart", () => {
    // Written to a shape tag on every chart, so it must not be a JSON blob.
    for (const kind of ["clustered", "stacked", "pie", "waterfall"] as const) {
      const fp = sceneFingerprint(buildChart({ ...sampleConfig(kind), ...DEFAULT_SIZE }));
      expect(fp).toMatch(/^[0-9a-z]{1,7}$/);
    }
  });
});

describe("every node-compatible change is a plan", () => {
  // THERE IS NO SHARE LIMIT ANY MORE. `worthUpdating` declined a plan that
  // changed more than 80% of the nodes, on the reasoning that a redraw is the
  // better-tested way to a clean chart. Measured on the real host on
  // 2026-12-23 (docs/evidence/live-2026-12-23.md, lim): 34 of 40 shapes written
  // in place took 37 to 40 s and finished 4 of 4, where the redraw of the same
  // edit took 87 to 133 s and failed or swapped the slide 2 of 4 times. What
  // protects the host is the size of one sync (`IN_PLACE_WRITES_PER_SYNC`).
  const upTo = (cfg: ChartConfig, next: ChartConfig) => {
    const a = buildChart(cfg);
    const b = buildChart(next);
    return { plan: planSceneUpdate(a, b), total: b.nodes.length };
  };
  const cfg = { ...sampleConfig("clustered"), ...DEFAULT_SIZE } as ChartConfig;

  it("returns the small edits and the wholesale ones alike", () => {
    const small = upTo(cfg, { ...cfg, title: "Another" });
    expect(small.plan?.changed.length, "a retitle is one node").toBe(1);
    const big = upTo(cfg, { ...cfg, scale: { max: 105 } });
    expect(big.plan, "a full rescale was declined").not.toBeNull();
    expect(big.plan!.changed.length / big.total, "the premise: most of the chart moves").toBeGreaterThan(0.5);
  });

  it("returns a near-total rewrite", () => {
    // CHANGED EXPECTATION. This was `worthUpdating(upTo(22), 24)` expecting
    // false ("a near-total rewrite took the fast path"). It now expects the
    // opposite on purpose: the limit is gone, so a rewrite of nearly every node
    // is a plan like any other. The in-place decision itself is pinned in
    // test/office-render.test.ts ("takes the fast path for a near-total rewrite").
    const next = {
      ...cfg,
      scale: { max: 105 },
      data: {
        categories: cfg.data.categories.map((c) => c + "x"),
        series: cfg.data.series.map((s) => ({ ...s, name: s.name + "2", values: s.values.map((v) => (v ?? 0) + 1) })),
      },
    } as ChartConfig;
    const { plan, total } = upTo(cfg, next);
    expect(plan, "a near-total rewrite was declined").not.toBeNull();
    expect(plan!.changed.length / total, "the premise: nearly every node changes").toBeGreaterThan(0.8);
  });

  it("still declines two scenes that are not node-compatible", () => {
    // The control: the plan is a judgement about SAFETY and that stays.
    const a = scene([rect("seg-0-0")]);
    const b = scene([rect("seg-0-0"), rect("seg-0-1")]);
    expect(planSceneUpdate(a, b)).toBeNull();
  });
});

/**
 * WHICH properties changed, not merely which nodes.
 *
 * `applyNodeInPlace` wrote every property of every changed node
 * unconditionally, and the host's own statement list puts one text node at
 * roughly twenty statements. A retitle changes one string and was sending all
 * twenty; `same scale across the deck` moves eighteen nodes of twenty-four and
 * was sending some three hundred and sixty statements to change seventy-two
 * numbers.
 *
 * The diff holds both scenes and is the only place that knows which of the
 * twenty are stale, so it now says. These tests pin what it says, because a
 * `parts` that under-reports writes a chart with stale values on the slide and
 * reports success — the same silent-wrong-answer class as the picture refusal.
 */
describe("which properties of a changed node actually differ", () => {
  const partsFor = (a: SceneNode, b: SceneNode) => planSceneUpdate(scene([a]), scene([b]))?.parts[0];

  it("names only the string for a retitle", () => {
    expect(partsFor(text("title"), text("title", "new"))).toEqual(["text"]);
  });

  it("names only the box when a bar is rescaled", () => {
    const a = rect("seg-0-0");
    const b = { ...rect("seg-0-0"), y: 4, h: 6 };
    expect(partsFor(a, b)).toEqual(["box"]);
  });

  it("names only the fill when a series is recoloured", () => {
    expect(partsFor(rect("seg-0-0"), rect("seg-0-0", 0, "#abcdef"))).toEqual(["fill"]);
  });

  it("names the box and the string when a label both moves and changes", () => {
    const a = text("label-0");
    const b = { ...text("label-0", "42"), y: 9 };
    expect(partsFor(a, b)).toEqual(["box", "text"]);
  });

  it("separates font from alignment", () => {
    expect(partsFor(text("title"), { ...text("title"), fontSize: 14 })).toEqual(["font"]);
    expect(partsFor(text("title"), { ...text("title"), align: "left" })).toEqual(["align"]);
    expect(partsFor(text("title"), { ...text("title"), bold: true })).toEqual(["font"]);
  });

  it("names the line when only the stroke changes", () => {
    const a = { ...rect("seg-0-0"), stroke: "#000000", strokeWidth: 1 };
    const b = { ...rect("seg-0-0"), stroke: "#ff0000", strokeWidth: 1 };
    expect(partsFor(a, b)).toEqual(["line"]);
  });

  /**
   * A NODE THAT DIFFERS BY JSON AND NAMES NO GROUP IS A REDRAW.
   *
   * This is the guard that keeps the optimisation honest as the scene type
   * grows. Add a field to `SceneNode` that the applier cannot write and
   * `changedGroups` returns nothing for it — at which point writing "only what
   * changed" would write NOTHING and report success, leaving the old value on
   * the slide. Refusing the plan sends it down the redraw path instead, which
   * is slower and correct.
   *
   * `opacity` stands in for that future field: it is not in `SceneNode`, so it
   * is cast in exactly as a stray property from a config would arrive.
   */
  it("refuses the whole plan when a node changed in a way no group covers", () => {
    const a = rect("seg-0-0");
    const b = { ...rect("seg-0-0"), opacity: 0.5 } as unknown as SceneNode;
    expect(planSceneUpdate(scene([a]), scene([b])), "wrote a change no group can apply").toBeNull();
  });

  /** Every changed node gets a list, and the two arrays stay in step. */
  it("keeps parts aligned with changed, index for index", () => {
    const before = scene([rect("seg-0-0"), text("title"), rect("seg-0-1")]);
    const after = scene([rect("seg-0-0"), text("title", "new"), rect("seg-0-1", 0, "#abcdef")]);
    const plan = planSceneUpdate(before, after)!;
    expect(plan.changed).toEqual([1, 2]);
    expect(plan.parts).toEqual([["text"], ["fill"]]);
  });
});
