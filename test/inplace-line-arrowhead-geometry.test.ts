// @vitest-environment jsdom
import { afterEach, describe, expect, it, vi } from "vitest";
import { insertSceneIntoSlide, listChartsInDeck, updateChartInSlide } from "../src/render/powerpoint";
import { setTracing, traceLog } from "../src/core/trace";
import { buildChart } from "../src/core/chart";
import { CHART_KINDS, sampleConfig } from "../src/core/samples";
import { arrowheadFrame, segmentShape } from "../src/core/geometry";
import { checkShapesAgainstScene, planSceneUpdate, segmentChangeInPlace } from "../src/core/scene-diff";
import type { ArrowheadNode, LineNode, Scene, SceneNode } from "../src/core/scene";
import type { ChartConfig } from "../src/core/types";
import { faults, installHost, makeSlide, rawShape, type FakeShape, type FakeSlide } from "./helpers/office-host";

/**
 * A line segment and an arrowhead are written in place.
 *
 * On the slide a diagonal line is a thin rectangle with `.rotation` and an
 * arrowhead a rotated triangle: one shape each, with a box and a turn that are
 * all writable. Before 2026-12-23 neither kind was updatable, so the default
 * chart (stacked, with a CAGR arrow) NEVER took the fast path — one number moves
 * `cagr-line` and `cagr-head` — and every edit of it paid a full redraw, which
 * on PowerPoint for the web is 30 to 150 seconds.
 *
 * The question under every test here is the one a person would ask: is the slide
 * after the in-place update the slide a fresh draw of the new config gives?
 */

afterEach(() => {
  vi.unstubAllGlobals();
  setTracing(false);
});

const FRAME = { left: 60, top: 90 };
const clone = (cfg: ChartConfig): ChartConfig => JSON.parse(JSON.stringify(cfg)) as ChartConfig;
const edited = (cfg: ChartConfig, change: (c: ChartConfig) => void): ChartConfig => {
  const next = clone(cfg);
  change(next);
  return next;
};
const stackedCagr = (): ChartConfig => clone(sampleConfig("stacked"));

/**
 * An outline as it looks, not as it was written. A new rectangle starts with its outline showing and
 * opaque, so the adder never says so; an update writes `visible = true` and `transparency = 0` because
 * the shape may have been drawn without or translucent (see `applyNodeInPlace`). Both are the host's
 * defaults, so they are the same outline.
 */
function outlineAsSeen(line: Record<string, unknown>): Record<string, unknown> {
  if (line.visible === true) delete line.visible;
  if (line.transparency === 0) delete line.transparency;
  return line;
}

/** Everything a person could see of one shape, and what a fresh draw would also have written. */
function look(s: FakeShape): unknown {
  const font = (s.textFrame as { textRange: { font: object; paragraphFormat: object } }).textRange;
  const round = (v: number) => Math.round(v * 1e6) / 1e6;
  return {
    name: s.name,
    type: s.type,
    geo: s.geo,
    box: [s.left, s.top, s.width, s.height].map(round),
    rotation: s.rotation === undefined ? undefined : round(s.rotation),
    fill: [s.fillColor, s.fillCleared, (s.fill as { transparency?: number }).transparency ?? 0],
    line: outlineAsSeen({ ...(s.lineFormat as Record<string, unknown>) }),
    text: s.text,
    font: { ...font.font },
    para: { ...font.paragraphFormat },
  };
}

const liveShapes = (slide: FakeSlide) => slide.created.filter((s) => !s.deleted && s.type !== "group");

async function draw(cfg: ChartConfig, group = true) {
  const slide = makeSlide("s1");
  installHost([slide], [], slide, () => true);
  if (!group) faults.refuseGroups = 99;
  await insertSceneIntoSlide(buildChart(cfg), { tagData: JSON.stringify(cfg), ...FRAME });
  faults.refuseGroups = 0;
  return slide;
}

const routeTaken = (): "in place" | "redraw" =>
  traceLog().entries.some((e) => e.message === "updated only the shapes that changed") ? "in place" : "redraw";

/** Draw `from`, update it to `to`, and say which way it went and what is on the slide after. */
async function updated(from: ChartConfig, to: ChartConfig, group = true) {
  const slide = await draw(from, group);
  const before = liveShapes(slide);
  const ids = before.map((s) => s.id);
  const target = (await listChartsInDeck()).charts[0].target;
  setTracing(true);
  await updateChartInSlide(buildChart(to), target, { tagData: JSON.stringify(to) });
  const route = routeTaken();
  setTracing(false);
  return { slide, route, ids, look: liveShapes(slide).map(look) };
}

async function fresh(cfg: ChartConfig, group = true): Promise<unknown[]> {
  return liveShapes(await draw(cfg, group)).map(look);
}

/** The first shape, and the first property of it, where two looks part company. */
function firstDifference(a: unknown[], b: unknown[]): string {
  if (a.length !== b.length) return `${a.length} shapes against ${b.length}`;
  for (let i = 0; i < a.length; i++) {
    const x = a[i] as Record<string, unknown>;
    const y = b[i] as Record<string, unknown>;
    for (const key of Object.keys(x))
      if (JSON.stringify(x[key]) !== JSON.stringify(y[key]))
        return `${String(x.name)}.${key}: in place ${JSON.stringify(x[key])}, fresh ${JSON.stringify(y[key])}`;
  }
  return "no difference found";
}

const byName = (slide: FakeSlide, name: string): FakeShape => {
  const found = liveShapes(slide).filter((s) => s.name === name);
  expect(found, `${name} is on the slide ${found.length} times`).toHaveLength(1);
  return found[0];
};

describe("the default chart, with its CAGR arrow", () => {
  it("takes the in-place path for a changed number, on the same shapes", async () => {
    const cfg = stackedCagr();
    const next = edited(cfg, (c) => (c.data!.series[0].values[3] = (c.data!.series[0].values[3] ?? 0) + 25));
    const got = await updated(cfg, next);
    expect(got.route, "the default chart still redraws for one number").toBe("in place");
    // The shapes that were on the slide are the shapes that are on it: nothing was deleted and redrawn.
    expect(liveShapes(got.slide).map((s) => s.id)).toEqual(got.ids);
  });

  it("leaves exactly the shapes a fresh draw of the new config gives, grouped and loose", async () => {
    for (const group of [true, false]) {
      const cfg = stackedCagr();
      const next = edited(cfg, (c) => (c.data!.series[0].values[3] = (c.data!.series[0].values[3] ?? 0) + 25));
      const got = await updated(cfg, next, group);
      expect(got.route).toBe("in place");
      expect(got.look, `grouped=${group}`).toEqual(await fresh(next, group));
    }
  });

  it("recolours the arrow with the rest of the ink, on the shapes it has", async () => {
    // The head's fill and the line's colour are the chart's text colour.
    const cfg = stackedCagr();
    const next = edited(cfg, (c) => (c.style = { ...(c.style ?? {}), text: "#aa0000" }));
    const got = await updated(cfg, next);
    expect(got.route, "a recolour of the ink redrew the chart").toBe("in place");
    const head = got.look.find((l) => (l as { name?: string }).name === "cagr-head") as { fill: unknown[] };
    expect(head.fill[0], "the arrowhead kept its old colour").toBe("#aa0000");
    expect(got.look).toEqual(await fresh(next));
  });

  it("moves the arrow: the line's rotation and the head's box and rotation really changed", async () => {
    const cfg = stackedCagr();
    const next = edited(cfg, (c) => (c.data!.series[0].values[3] = (c.data!.series[0].values[3] ?? 0) + 25));
    const before = await draw(cfg);
    const line0 = look(byName(before, "cagr-line")) as { box: number[]; rotation: number };
    const head0 = look(byName(before, "cagr-head")) as { box: number[]; rotation: number };
    const got = await updated(cfg, next);
    const find = (n: string) => got.look.find((l) => (l as { name?: string }).name === n) as typeof line0;
    // Not asserting a direction, only that this edit is one the arrow follows: without it the
    // equality above could be two unmoved arrows.
    expect(find("cagr-line").rotation).not.toBe(line0.rotation);
    expect(find("cagr-head").rotation).not.toBe(head0.rotation);
    expect(find("cagr-head").box).not.toEqual(head0.box);
  });
});

/** One edit per row: what a person does most. */
const EDITS: Record<string, (c: ChartConfig) => void> = {
  "one number": (c) => {
    const s = c.data?.series?.[0];
    if (s?.values?.length) s.values[0] = (s.values[0] ?? 0) + 7;
  },
  title: (c) => {
    c.title = "A different title";
  },
  "a category name": (c) => {
    if (c.data?.categories?.length) c.data.categories[0] = "Renamed";
  },
  colour: (c) => {
    c.style = { ...(c.style ?? {}), palette: ["#aa3300", "#0055aa", "#118844", "#996600", "#552288", "#007788"] };
  },
  decimals: (c) => {
    c.numberFormat = { ...(c.numberFormat ?? {}), decimals: 1 };
  },
};

describe("every kind, every ordinary edit: in place equals a fresh draw", () => {
  const kinds = CHART_KINDS.map((k) => k.kind);
  it("leaves what a fresh draw of the new config gives wherever it takes the fast path", async () => {
    const wrong: string[] = [];
    let inPlace = 0;
    let withTurned = 0;
    const redrawn: string[] = [];
    for (const kind of kinds) {
      for (const [edit, change] of Object.entries(EDITS)) {
        const cfg = clone(sampleConfig(kind));
        const next = edited(cfg, change);
        let got;
        try {
          got = await updated(cfg, next);
        } catch (e) {
          wrong.push(`${kind} / ${edit}: threw ${(e as Error).message}`);
          continue;
        }
        if (got.route === "redraw") {
          redrawn.push(`${kind}/${edit}`);
          continue;
        }
        inPlace++;
        const prevScene = buildChart(cfg);
        const nextScene = buildChart(next);
        const moved = planSceneUpdate(prevScene, nextScene)?.changed ?? [];
        const turned = moved.some((i) => ["line", "arrowhead"].includes(nextScene.nodes[i].kind));
        if (turned) withTurned++;
        const want = await fresh(next);
        if (JSON.stringify(got.look) !== JSON.stringify(want))
          wrong.push(`${kind} / ${edit}: ${firstDifference(got.look, want)}`);
      }
    }
    expect(wrong, "an in-place update left shapes a fresh draw would not").toEqual([]);
    // The differential is only worth anything if it reached the new kinds.
    // 7 of the 125 when written (2026-12-23); before lines and arrowheads were writable it was 0.
    expect(withTurned, "too few in-place updates in this sweep wrote a line or an arrowhead").toBeGreaterThanOrEqual(5);
    expect(inPlace).toBeGreaterThan(0);
  });
});

const line = (over: Partial<LineNode> = {}): LineNode => ({
  kind: "line",
  x1: 10,
  y1: 10,
  x2: 110,
  y2: 60,
  stroke: "#112233",
  strokeWidth: 2,
  name: "cagr-line",
  ...over,
});
const head = (over: Partial<ArrowheadNode> = {}): ArrowheadNode => ({
  kind: "arrowhead",
  x: 110,
  y: 60,
  angle: 27,
  size: 5,
  fill: "#112233",
  name: "cagr-head",
  ...over,
});
const scene = (nodes: SceneNode[]): Scene => ({ width: 480, height: 270, nodes });
const plan = (a: SceneNode, b: SceneNode, rotatable = true) => planSceneUpdate(scene([a]), scene([b]), rotatable);

describe("what the planner will not write onto a shape", () => {
  it("takes a diagonal moved, recoloured or re-weighted, naming only what changed", () => {
    expect(plan(line(), line({ x2: 130, y2: 20 }))!.parts).toEqual([["box"]]);
    expect(plan(line(), line({ stroke: "#ff0000" }))!.parts).toEqual([["line"]]);
    // A rotated rectangle's weight is its height, so it is a box change.
    expect(plan(line(), line({ strokeWidth: 4 }))!.parts).toEqual([["box"]]);
    expect(plan(head(), head({ angle: 40 }))!.parts).toEqual([["box"]]);
    expect(plan(head(), head({ fill: "#ff0000" }))!.parts).toEqual([["fill"]]);
  });

  it("refuses a diagonal that becomes axis-parallel, and back", () => {
    expect(plan(line(), line({ y2: 10 }))).toBeNull();
    expect(plan(line({ y2: 10 }), line())).toBeNull();
    // 0.3pt is under the half-point floor addSegment draws as addLine.
    expect(plan(line(), line({ y2: 10.3 }))).toBeNull();
  });

  it("refuses a dashed diagonal that flips from falling to rising (addLine to lineInverse)", () => {
    const dashed = { dash: [4, 2] };
    expect(plan(line(dashed), line({ ...dashed, y1: 60, y2: 10 }))).toBeNull();
    // The same direction is a plain box write on a connector.
    expect(plan(line(dashed), line({ ...dashed, x2: 140 }))!.parts).toEqual([["box"]]);
  });

  it("refuses a dash that is added, removed or changes style", () => {
    expect(plan(line(), line({ dash: [4, 2] }))).toBeNull();
    expect(plan(line({ dash: [4, 2] }), line())).toBeNull();
    expect(plan(line({ dash: [1, 2] }), line({ dash: [6, 3] }))).toBeNull();
    // A dash array that specifies no dash is not a dash.
    expect(plan(line(), line({ dash: [] }))!.parts).toEqual([["line"]]);
  });

  it("refuses an arrowhead that appears or vanishes, which is a different number of shapes", () => {
    expect(planSceneUpdate(scene([line()]), scene([line(), head()]))).toBeNull();
    expect(planSceneUpdate(scene([line(), head()]), scene([line()]))).toBeNull();
  });

  it("refuses any line or arrowhead change on a host that cannot rotate", () => {
    expect(plan(line(), line({ x2: 130 }), false)).toBeNull();
    expect(plan(head(), head({ angle: 40 }), false)).toBeNull();
    // and says nothing against a plan that touches neither
    const text = {
      kind: "text",
      x: 0,
      y: 0,
      w: 40,
      h: 10,
      text: "a",
      fontSize: 10,
      color: "#000",
      align: "center",
      valign: "middle",
      name: "t",
    } as const;
    expect(planSceneUpdate(scene([line(), text]), scene([line(), { ...text, text: "b" }]), false)).not.toBeNull();
  });

  it("answers the same question as the adder: segmentChangeInPlace is segmentShape's kind", () => {
    expect(segmentChangeInPlace(line(), line({ x2: 300 }), true)).toBe(true);
    expect(segmentChangeInPlace(line(), line({ y2: 10 }), true)).toBe(false);
  });
});

describe("the one function that gives a shape its box", () => {
  it("is the box a fresh draw writes, for a segment and for an arrowhead", async () => {
    const cfg = stackedCagr();
    const scene = buildChart(cfg);
    const slide = await draw(cfg, false);
    for (const n of scene.nodes) {
      if (n.kind === "line") {
        const seg = segmentShape(n.x1, n.y1, n.x2, n.y2, n.strokeWidth, n.dash, true);
        const s = byName(slide, n.name!);
        expect([s.left - FRAME.left, s.top - FRAME.top, s.width, s.height].map((v) => +v.toFixed(6))).toEqual(
          [seg.left, seg.top, seg.width, seg.height].map((v) => +v.toFixed(6)),
        );
      }
      if (n.kind === "arrowhead") {
        const f = arrowheadFrame(n.x, n.y, n.size, n.angle);
        const s = byName(slide, n.name!);
        expect([s.left - FRAME.left, s.top - FRAME.top, s.width, s.height, s.rotation]).toEqual([
          f.left,
          f.top,
          f.width,
          f.height,
          f.rotation,
        ]);
      }
    }
  });
});

describe("what an update that cannot land leaves on the slide", () => {
  it("redraws, and the slide is a fresh draw, when a write to the arrowhead is refused halfway", async () => {
    const cfg = stackedCagr();
    const next = edited(cfg, (c) => (c.data!.series[0].values[3] = (c.data!.series[0].values[3] ?? 0) + 25));
    const slide = await draw(cfg);
    // The bars and the arrow's line are written first; the head's rotation is refused, as a host that
    // takes a box and then declines a turn would.
    const headShape = byName(slide, "cagr-head");
    Object.defineProperty(headShape, "rotation", {
      get: () => 0,
      set: () => {
        throw new Error("rotation is refused on this shape");
      },
      configurable: true,
    });
    const target = (await listChartsInDeck()).charts[0].target;
    setTracing(true);
    await updateChartInSlide(buildChart(next), target, { tagData: JSON.stringify(next) });
    expect(routeTaken(), "a refused write was reported as an in-place success").toBe("redraw");
    expect(
      traceLog().entries.some((e) => e.message === "in-place update refused — redrawing instead"),
      "the refusal was not traced",
    ).toBe(true);
    setTracing(false);
    // What the user gets is a complete chart of the new config, once: nothing half-written, nothing doubled.
    expect(headShape.deleted, "the shape that refused the write was left on the slide").toBe(true);
    expect(liveShapes(slide).map(look)).toEqual(await fresh(next));
  });

  it("redraws a chart whose stored fingerprint is not the scene it draws (a chart from an older build)", async () => {
    const cfg = stackedCagr();
    const next = edited(cfg, (c) => (c.data!.series[0].values[3] = (c.data!.series[0].values[3] ?? 0) + 25));
    const slide = await draw(cfg);
    const tagged = slide.created.find((s) => s.tagStore.has("POWERCHART_SCENE") && !s.deleted)!;
    tagged.tagStore.set("POWERCHART_SCENE", "an-older-build");
    const target = (await listChartsInDeck()).charts[0].target;
    setTracing(true);
    await updateChartInSlide(buildChart(next), target, { tagData: JSON.stringify(next) });
    expect(routeTaken(), "a chart another engine drew was updated in place").toBe("redraw");
    setTracing(false);
    expect(liveShapes(slide).map(look)).toEqual(await fresh(next));
  });

  it("does not take the fast path when the user resized the chart, with a line in the change", async () => {
    const cfg = stackedCagr();
    const next = edited(cfg, (c) => (c.data!.series[0].values[3] = (c.data!.series[0].values[3] ?? 0) + 25));
    const slide = await draw(cfg, false);
    for (const s of liveShapes(slide)) {
      s.left = FRAME.left + (s.left - FRAME.left) * 1.5;
      s.width = s.width * 1.5;
    }
    const target = (await listChartsInDeck()).charts[0].target;
    setTracing(true);
    await updateChartInSlide(buildChart(next), target, { tagData: JSON.stringify(next) });
    expect(routeTaken(), "a stretched chart took the in-place path for a geometry change").toBe("redraw");
    setTracing(false);
  });
});

describe("a resize is noticed by a line that is not turned", () => {
  const horizontal = (w: number): LineNode => line({ x1: 0, y1: 50, x2: w, y2: 50, name: "gridline-0" });
  const shapeOf = (width: number, height: number) => [{ name: "gridline-0", width, height }];

  it("agrees with a gridline at its drawn size and objects to one that was stretched", () => {
    const s = scene([horizontal(200)]);
    expect(checkShapesAgainstScene(s, shapeOf(200, 0.5), { sizes: true })).toMatchObject({ sizes: 1, off: null });
    const off = checkShapesAgainstScene(s, shapeOf(300, 0.5), { sizes: true }).off;
    expect(off).toMatchObject({ what: "size", index: 0, expected: [200, 0.5], found: [300, 0.5] });
  });

  it("reads no size for a diagonal, whose host box may be the one before or after its turn", () => {
    const got = checkShapesAgainstScene(scene([line()]), shapeOf(5, 5), { sizes: true });
    expect(got.off).toBeNull();
    expect(got.sizes).toBe(0);
  });
});

/** A rectangle as `addGeometricShape` hands it back, which is the handle an updater writes through. */
function aRectangle(): FakeShape {
  const slide = makeSlide("s1");
  installHost([slide], [], slide, () => true);
  const shapes = (slide as unknown as { shapes: { addGeometricShape(t: string, b: object): FakeShape } }).shapes;
  return shapes.addGeometricShape("rectangle", { left: 0, top: 0, width: 10, height: 2 });
}

describe("the offline host refuses what the real one has no setter for", () => {
  it("takes a rotation and keeps it, and a height that a later read sees", () => {
    const handle = aRectangle();
    handle.rotation = 33;
    handle.height = 7;
    const raw = rawShape(handle);
    expect([raw.rotation, raw.height]).toEqual([33, 7]);
  });

  it("throws on a write to a read-only member of a shape, its outline or its fill", () => {
    const handle = aRectangle();
    expect(() => ((handle as unknown as { type: string }).type = "line")).toThrow(/no setter/);
    expect(() => ((handle.lineFormat as Record<string, unknown>).width = 3)).toThrow(/no setter/);
    expect(() => ((handle.fill as unknown as Record<string, unknown>).color = "#fff")).toThrow(/no setter/);
    // the writable ones still take a write
    expect(() => {
      handle.lineFormat.weight = 3;
      handle.lineFormat.color = "#fff";
      handle.rotation = 10;
    }).not.toThrow();
  });
});
