import type { ChartConfig, ChartStyle, Decorations } from "./types";
import { clippedText, isDrawableNode, type SceneNode } from "./scene";
import { MIN_LABEL_FS } from "./layout/frame";

/**
 * WHAT THE END OF `buildChart` MAY TAKE OUT OF A SCENE, asked of one node.
 *
 * The node budget (`node-budget.ts`) stops a build that is going to be refused, and the refusal it stands in for
 * is `assertDrawable`'s, which counts the scene `buildChart` RETURNS. That scene is not the one the layouts
 * built: the passes at the end of `buildChart` remove nodes from it, and a layout that counted its own array
 * counted nodes that were never going to be drawn. A 3202-category column chart builds 131,324 nodes, 3,202 of
 * them category names a narrow plot has cut down to "", and returns 128,122: drawable, and stopped at 131,083.
 *
 * So the budget does not count what these passes may remove. Each pass is listed here once, with the question
 * it asks, and the answer is a SUPERSET of what the pass really removes: asking too much of it only makes the
 * budget stop a little later, asking too little would stop a build whose scene fits.
 *
 *   - `finiteNodes`: a node that is not finite, or lacks a number its kind needs, or is a polygon of no area.
 *   - `aboveLabelFloor`: a label below `MIN_LABEL_FS`, on a chart whose own font is above it.
 *   - `clipTextToFrame`: a label with no text, or one the frame leaves no room to show (`clippedText`).
 *   - `unplaceableComboLabels`: the family `tightLabelPriority` does not favour (the column totals, or a
 *     combo line's point labels), where it still collides.
 *   - `settleValueLineLabels`: a combo line's point label under a value line's number.
 *   - `clearGrandTotal`: the grand total, where the growth arrow leaves it no place.
 *   - `trimCalloutTails`: a callout's tail, the one non-text node any of them takes, and only where a chart has callouts.
 *   - `settleBandLabels`: a band's name.
 *   - `tickLabelsUnderPointLabels`: an axis tick number.
 *   - `settleGrowthCaption`: the growth arrow's caption, which is drawn after the layout has been counted.
 *   - `applyLabelOffsets`: moves a label a person chose, so it may leave the frame after it was counted.
 *
 * Nothing else the end of `buildChart` does takes a node away. Scenes only grow after the layout, never shrink, by
 * anything but these.
 */
export interface EndPassContext {
  /** The frame `clipTextToFrame` clips to. */
  width: number;
  /** The chart's own font size, which `aboveLabelFloor` compares against the floor. */
  baseFontSize: number;
  /** Which of the combo drop's two families may go. */
  priority: "columns" | "line";
  /** The names `labelOffsets` nudges. */
  moved: ReadonlySet<string>;
}

/** The names each `labelOffsets` object nudges, which a chart and each of its small-multiples panels share. */
const movedNames = new WeakMap<object, ReadonlySet<string>>();

function movedBy(offsets: ChartConfig["labelOffsets"]): ReadonlySet<string> {
  if (!offsets) return new Set();
  let names = movedNames.get(offsets);
  if (!names) movedNames.set(offsets, (names = new Set(Object.keys(offsets))));
  return names;
}

/** The context `buildChart` has by the time it lays a chart out. */
export function endPassContext(cfg: ChartConfig, style: ChartStyle, decor: Decorations): EndPassContext {
  return {
    width: cfg.width,
    baseFontSize: style.fontSize,
    priority: decor.tightLabelPriority ?? "columns",
    moved: movedBy(cfg.labelOffsets),
  };
}

const BAND_OR_TICK = /^(band-label-|x-axis$|y-axis$)/;
const TOTALS = /^total-/;
const POINT_LABELS = /^(?:combo-label-|grand-total$)/;

/** Might the end of `buildChart` take this node out of the scene it returns? */
export function mayBeRemovedByEndPass(n: SceneNode, ctx: EndPassContext): boolean {
  if (!isDrawableNode(n)) return true;
  if (n.kind !== "text") return /^callout-tail-/.test(n.name ?? "");
  if (!n.text) return true;
  if (ctx.baseFontSize >= MIN_LABEL_FS + 1 && n.fontSize < MIN_LABEL_FS - 1e-9) return true;
  const name = n.name ?? "";
  if (name && ctx.moved.has(name)) return true;
  // A point label goes whatever the priority, under a value line's number.
  if (BAND_OR_TICK.test(name) || POINT_LABELS.test(name) || (ctx.priority === "line" && TOTALS.test(name))) return true;
  return clippedText(n, ctx.width) === "";
}
