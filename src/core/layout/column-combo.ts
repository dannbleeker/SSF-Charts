/**
 * Combo chart: a column (or waterfall, mekko, area) base with line and marker series drawn over it. Split out of
 * `column.ts`, which still exports `layoutCombo`; the base, the secondary axis and the overlay live in `combo-base.ts`,
 * `combo-axis.ts` and `combo-overlay.ts`.
 */
import { extraLinesHeight, type RectNode, type Scene, type SceneNode, type TextNode } from "../scene";
import type { ChartConfig, ChartStyle, Decorations, Series } from "../types";
import { comboBaseLayout, comboPlan, type ComboPlan } from "./combo-base";
import { differenceArrowEnd, endBaselineAtStrip, secondaryAxis } from "./combo-axis";
import { comboOverlay, drawComboLine } from "./combo-overlay";
import {
  MAX_LABELS,
  clearSegmentLabelsOfMarks,
  separateNeighbourLabels,
  separatePointLabels,
  separateSidewaysLabels,
  lineMeetsBox,
} from "./line-labels";
import { BoxHash, gridCellRobust } from "../grid";
import { lineBox } from "./step-off";
import { standingTexts, tightBox, type Box } from "../collide";
import { applyGutterSpread, settleSidewaysNames } from "./combo-names";
import { settleDipNumbers } from "./combo-dips";
import { drawsLogAxis, onLogAxis, pointLabelLines, printedSeriesName } from "./frame";
import type { LayoutResult } from "./column";
import { pushAll } from "../agg";

/**
 * A combo's `seriesLevels` IN THE CONFIG'S INDEXING, the one a decoration's `series` was written against, with the
 * lines in it. The base layout was handed only the COLUMNS, so the levels it publishes (`colLevels`) are indexed by
 * that subset: read as the config's, `series: 1` would run past the end or name the wrong series.
 *
 * A line's level is its own value where it shares the columns' scale. On a secondary or independent axis its value is
 * not a height on the scale `valueToY` maps, so it gets NaN rather than a number that would be drawn in the wrong
 * place (see `levelOf` in `decor.ts`). Sideways nothing is drawn.
 */
function comboSeriesLevels(
  series: ChartConfig["data"]["series"],
  cols: ChartConfig["data"]["series"],
  colLevels: number[][],
  linesShareScale: boolean,
): number[][] {
  const colAt = new Map(cols.map((s, i) => [s, i] as const));
  return colLevels.map((row, c) =>
    series.map((s) => {
      const k = colAt.get(s);
      return k !== undefined ? row[k] : linesShareScale ? (s.values[c] ?? NaN) : NaN;
    }),
  );
}

/**
 * A combo's `seriesX` in the config's indexing, like `comboSeriesLevels`: a column keeps the place the base gave it and a
 * line's point stands on the category's centre.
 */
function comboSeriesX(
  series: ChartConfig["data"]["series"],
  cols: ChartConfig["data"]["series"],
  colXs: number[][],
  categoryX: number[],
): number[][] {
  const colAt = new Map(cols.map((s, i) => [s, i] as const));
  return colXs.map((row, c) =>
    series.map((s) => {
      const k = colAt.get(s);
      return k !== undefined ? row[k] : categoryX[c];
    }),
  );
}

/**
 * The config with a gap for every point of a line that has no place on the logarithmic axis it shares with the columns: zero and
 * less, as on a line chart (`onLogAxis`). The SAME object when there is none.
 */
function lessOffLogAxis(cfg: ChartConfig): ChartConfig {
  const { lines, secondary, independent } = comboPlan(cfg);
  if (!drawsLogAxis(cfg) || secondary || independent) return cfg;
  const off = (v: number | null | undefined) => v != null && onLogAxis(v) === null;
  if (!lines.some((s) => s.values.some(off))) return cfg;
  const series = cfg.data.series.map((s) => (lines.includes(s) ? { ...s, values: s.values.map(onLogAxis) } : s));
  return { ...cfg, data: { ...cfg.data, series } };
}

/**
 * Combo chart: stacked columns plus line series drawn over them on the same value axis. Series with `type: "line"`
 * become lines; if none is marked, the last series does.
 */
export function layoutCombo(asked: ChartConfig, style: ChartStyle, decor: Decorations, again = false): LayoutResult {
  const cfg = lessOffLogAxis(asked);
  const plan = comboPlan(cfg);
  const { lines, cols, secondary, independent } = plan;
  const result = comboBaseLayout(cfg, style, decor, plan);
  const { anchors, nodes } = result;
  // Horizontal (bar) base: the value axis runs left-to-right, and `categoryX` holds each category's Y centre, so the
  // overlay is drawn against the other axis.
  const H = !!cfg.horizontal;
  const linesShareScale = !H && !secondary && !independent;
  // A base that publishes no levels (a waterfall) still has the lines' own, which a decoration's `series` may name.
  anchors.seriesLevels = comboSeriesLevels(
    cfg.data.series,
    cols,
    anchors.seriesLevels ?? cfg.data.categories.map(() => []),
    linesShareScale,
  );
  if (anchors.seriesX) anchors.seriesX = comboSeriesX(cfg.data.series, cols, anchors.seriesX, anchors.categoryX);
  // No value→q map on the base and no line axis at all: nothing to overlay. Read the map that matches the
  // ORIENTATION: `valueToY` is undefined on every horizontal base.
  const baseMap = H ? anchors.valueToX : anchors.valueToY;
  if (!baseMap && !secondary && !independent) return result;
  // Where the axis could not be stretched (a set maximum, a waterfall's own top, powers of ten), the plot gives up the
  // room, as a line chart's does.
  const short = !again && linesShareScale ? roomShortOverLine(plan, cfg.data.categories, style, decor, anchors) : 0;
  if (short > 0) return layoutCombo(asked, style, { ...decor, headroom: (decor.headroom ?? 0) + short }, true);

  /** Value → coordinate along the value axis (x when horizontal, y when not). */
  let lineToY = baseMap ?? ((v: number) => (H ? anchors.plot.x + v : anchors.plot.y + anchors.plot.h - v));
  if (secondary) {
    const axis = secondaryAxis(
      cfg,
      style,
      anchors,
      nodes,
      plan.lineMin,
      plan.lineMax,
      differenceArrowEnd(cfg, decor, anchors),
    );
    lineToY = axis.toY;
    if (!H) endBaselineAtStrip(nodes, axis.nodes);
    pushAll(nodes, axis.nodes);
  }
  const overlay = comboOverlay(cfg, style, decor, plan, result, lineToY);
  lines.forEach((s: Series, li) => drawComboLine(overlay, s, li));
  if (H) {
    // Sideways, the numbers of close lines stand beside their marks in one row, as a sideways line chart's do.
    const marks = new Map<string, number>();
    for (const n of nodes)
      if (n.kind === "rect" && n.name?.startsWith("combo-marker-"))
        marks.set(n.name.replace("marker", "label"), n.x + n.w / 2);
    const right = anchors.plot.x + anchors.plot.w;
    separateSidewaysLabels(nodes, marks, style.fontSize, anchors.plot.x, right, cfg.height, standingTexts(nodes));
  }
  placeColumnThenLineNumbers(nodes, H, anchors.plot, style, cfg.width);
  // ONE SPREAD OVER THE WHOLE GUTTER, replacing the column-only one: `layoutColumns` has already spread its own names
  // down this strip, knowing nothing of the lines, so those nodes are removed and the strip is laid out again with
  // every name in it, which gives a pitch that accounts for all of them. Skipped when there is nothing to add, so an
  // ordinary column chart is untouched, and so is a horizontal combo, whose line names sit on the plot.
  //
  // NOT WHEN THE SECONDARY AXIS IS IN THIS GUTTER TOO: the spread fills the strip top to bottom and the secondary tick
  // numbers occupy the same x, so the merged spread would cross the whole strip and the yield below would delete the
  // ticks. Those charts keep the old arrangement, THE LINE DRAWING ITS OWN NAME ABOVE ITS LAST POINT.
  //
  // AND THE OLD ARRANGEMENT STOPS WHERE ITS NAME HAS NOWHERE TO STAND (see `uprightNameSlot`): a name that is homeless
  // takes the strip to the spread after all, for that chart only, and where even the spread has nothing to give, each
  // homeless name shrinks into what room is left.
  const { gutterExtras, homeless, spareExtras } = overlay;
  const spread = gutterExtras.length ? gutterExtras : homeless.length ? spareExtras : [];
  const spreadApplied =
    spread.length > 0 &&
    applyGutterSpread(nodes, plan.colCfg, style, decor, result.anchors, spread, spread === spareExtras);
  // No spread to be had, so each name without a place shrinks into the room there is, down to the size below which no
  // label in this engine is drawn, and is left out only if there is none at that size either.
  if (!spreadApplied) for (const shrink of homeless) shrink();
  return result;
}

/** Whether a column's number may take a corner of its bar in the scene being built: see `buildComboBothWays`. */
let corners = false;

/**
 * A combo's scene, built a second time where a line's number was left out or a column's number is left with a line or
 * its marker through it. A column's number that may take a corner of its bar can stand where a line's number would go,
 * and can also be what leaves it room, and only the finished chart says which: the build that says more of the lines'
 * numbers is kept, then the one with fewer of the columns' numbers struck, then the first.
 */
export function buildComboBothWays(build: () => Scene): Scene {
  const before = corners;
  corners = false;
  try {
    const plain = build();
    const count = (scene: Scene, name: RegExp) => scene.nodes.filter((n) => name.test(n.name ?? "")).length;
    const struck = struckColumnNumbers(plain.nodes);
    const said = count(plain, /^combo-label-/);
    if (!count(plain, /^label-\d/) || (said >= count(plain, /^combo-marker-/) && !struck)) return plain;
    corners = true;
    const other = build();
    const more = count(other, /^combo-label-/) - said;
    return more > 0 || (!more && struckColumnNumbers(other.nodes) < struck) ? other : plain;
  } finally {
    corners = before;
  }
}

/** Column numbers times line strokes past which the struck ones are not counted. */
const MAX_STRUCK_TESTS = 1_000_000;

/** How many of the columns' numbers have a combo line or one of its markers through their digits. */
function struckColumnNumbers(nodes: readonly SceneNode[]): number {
  const strokes = nodes.filter(
    (n) => (n.kind === "line" || n.kind === "rect") && /^combo-(line|marker)-/.test(n.name ?? ""),
  );
  const labels = nodes.filter((n): n is TextNode => n.kind === "text" && /^label-\d/.test(n.name ?? ""));
  // It only chooses between two placements, and steep lines fill the index, so past a budget both count none struck.
  if (!labels.length || labels.length > MAX_LABELS || labels.length * strokes.length > MAX_STRUCK_TESTS) return 0;
  const boxes = strokes.map((s) => (s.kind === "line" ? lineBox(s) : (s as RectNode)));
  const index = new BoxHash<{ box: Box; node: SceneNode }>(gridCellRobust(boxes));
  strokes.forEach((node, i) => index.insert(boxes[i], { box: boxes[i], node }));
  return labels.filter((n) => {
    const t = tightBox(n);
    const c = { x: t.x + 1, y: t.y + t.h * 0.28, w: t.w - 2, h: t.h * 0.44 };
    return index.some(c, ({ box: b, node }) =>
      node.kind === "line"
        ? lineMeetsBox(node, c)
        : b.x < c.x + c.w && c.x < b.x + b.w && b.y < c.y + c.h && c.y < b.y + b.h,
    );
  }).length;
}

/** The column numbers, then the lines' own, placed against where those end up. */
function placeColumnThenLineNumbers(nodes: SceneNode[], H: boolean, plot: Box, style: ChartStyle, width: number): void {
  // The column's own numbers step off the line's marks, so the line's numbers below are placed against where they end up.
  clearSegmentLabelsOfMarks(nodes, H, plot, style.text, corners);
  if (H) settleSidewaysNames(nodes, width);
  if (!H) {
    // Upright, the numbers of close lines are kept off one another as a line chart's are: a label hangs
    // `fontSize * 1.65` over its point, and one that cannot be placed clear is drawn where it hung.
    // Every marker, numbered or not: a number must stay off the point of a line whose own was left out too.
    const marks = new Map<string, number>();
    for (const n of nodes)
      if (n.kind === "rect" && n.name?.startsWith("combo-marker-"))
        marks.set(n.name.replace("marker", "label"), n.y + n.h / 2);
    for (const n of nodes)
      // A number hung under its point has its mark already, or none to step around.
      if (n.kind === "text" && n.name?.startsWith("combo-label-") && !marks.has(n.name))
        marks.set(n.name, n.y + n.fontSize * 1.65);
    const onEdge = columnTops(nodes);
    const bottom = plot.y + plot.h;
    separatePointLabels(nodes, marks, style.fontSize, bottom, standingTexts(nodes), onEdge);
    // Asked afresh: the numbers the pass above moved stand elsewhere now.
    separateNeighbourLabels(nodes, marks, style.fontSize, bottom, true, standingTexts(nodes), onEdge);
    settleDipNumbers(nodes, style.background, plot.y + plot.h);
  }
}

/** How far the number over the highest line point would stick out of the canvas: it stands 1.65 em over its point. */
function roomShortOverLine(
  { lineTop, lines }: ComboPlan,
  categories: readonly string[],
  style: ChartStyle,
  decor: Decorations,
  anchors: LayoutResult["anchors"],
) {
  if (!decor.segmentLabels || lineTop === undefined || !anchors.valueToY) return 0;
  const point = anchors.valueToY(lineTop);
  // A point above the plot is off a maximum set too low, which no room over the plot mends.
  const names = lines.map(printedSeriesName);
  const over = style.fontSize * 1.65 + extraLinesHeight(pointLabelLines(decor, names, categories), style.fontSize);
  return point < anchors.plot.y - 0.5 ? 0 : over - point;
}

/** Whether a number stands across a column's top, half on the fill and half off it, where one ink cannot serve both well. */
function columnTops(nodes: readonly SceneNode[]): (b: Box) => boolean {
  // Each top edge is filed once: asked of every column, every spot of every number took seconds.
  const tops = new BoxHash<RectNode>(32);
  for (const n of nodes)
    if (n.kind === "rect" && /^(?:seg|bar)-/.test(n.name ?? "")) tops.insert({ x: n.x, y: n.y, w: n.w, h: 0 }, n);
  return (b) => tops.some(b, (c) => b.x < c.x + c.w && b.x + b.w > c.x && b.y + 1 < c.y && b.y + b.h - 1 > c.y);
}
