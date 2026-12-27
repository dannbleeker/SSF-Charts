/**
 * Combo chart: a column (or waterfall, mekko, area) base with line and marker
 * series drawn over it. Split out of `column.ts`, which still exports
 * `layoutCombo`; the base, the secondary axis and the overlay live in `combo-base.ts`,
 * `combo-axis.ts` and `combo-overlay.ts`.
 */
import type { ChartConfig, ChartStyle, Decorations, Series } from "../types";
import { comboBaseLayout, comboPlan } from "./combo-base";
import { secondaryAxis } from "./combo-axis";
import { comboOverlay, drawComboLine } from "./combo-overlay";
import { clearSegmentLabelsOfMarks, separatePointLabels, separateSidewaysLabels } from "./line-labels";
import { standingTexts } from "../collide";
import { applyGutterSpread, settleSidewaysNames } from "./combo-names";
import { settleDipNumbers } from "./combo-dips";
import type { LayoutResult } from "./column";
import { pushAll } from "../agg";

/**
 * A combo's `seriesLevels` IN THE CONFIG'S INDEXING, the one a decoration's
 * `series` was written against, with the lines in it.
 *
 * The base layout was handed only the COLUMNS (`cols`), so the levels it
 * publishes (`colLevels`) are indexed by that subset. `difference.series: 1` on a
 * combo whose line is series 1 read past the end of it and fell back to the
 * column total ("+100%" over a flat line), and with the line written FIRST the
 * same index named a column — a different series' level, silently.
 *
 * A line's level is its own value where it shares the columns' scale. On a
 * secondary or independent axis its value is not a height on the scale
 * `valueToY` maps, so it gets NaN rather than a number that would be drawn in
 * the wrong place — see `levelOf` in `decor.ts`. Sideways nothing is drawn.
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
      return k !== undefined ? row[k] : linesShareScale ? (s.values[c] ?? 0) : NaN;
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
 * Combo chart, think-cell style: stacked columns plus line series drawn over
 * them on the same value axis. Series with `type: "line"` become lines; if
 * none is marked, the last series does.
 */
export function layoutCombo(cfg: ChartConfig, style: ChartStyle, decor: Decorations): LayoutResult {
  const plan = comboPlan(cfg);
  const { lines, cols, secondary, independent } = plan;
  const result = comboBaseLayout(cfg, style, decor, plan);
  const { anchors, nodes } = result;
  // Horizontal (bar) base: the value axis runs left-to-right, and `categoryX`
  // holds each category's Y centre. The overlay is the same line drawn against
  // the other axis — before this it was drawn with the category's Y in the X
  // slot, so a horizontal Pareto (`pareto: true` keeps `horizontal`) rendered
  // its bars correctly and its cumulative-% line at ninety degrees to them.
  const H = !!cfg.horizontal;
  const linesShareScale = !H && !secondary && !independent;
  if (anchors.seriesLevels)
    anchors.seriesLevels = comboSeriesLevels(cfg.data.series, cols, anchors.seriesLevels, linesShareScale);
  if (anchors.seriesX) anchors.seriesX = comboSeriesX(cfg.data.series, cols, anchors.seriesX, anchors.categoryX);
  // No value→q map on the base and no line axis at all → nothing to overlay.
  // Read the map that matches the ORIENTATION: `valueToY` is undefined on every
  // horizontal base, which used to drop each overlay series silently, while the
  // chart's accessible description still listed it.
  const baseMap = H ? anchors.valueToX : anchors.valueToY;
  if (!baseMap && !secondary && !independent) return result;

  /** Value → coordinate along the value axis (x when horizontal, y when not). */
  let lineToY = baseMap ?? ((v: number) => (H ? anchors.plot.x + v : anchors.plot.y + anchors.plot.h - v));
  if (secondary) {
    const axis = secondaryAxis(cfg, style, anchors, nodes, plan.lineMin, plan.lineMax);
    lineToY = axis.toY;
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
    separateSidewaysLabels(nodes, marks, style.fontSize, anchors.plot.x, anchors.plot.x + anchors.plot.w);
  }
  // The column's own numbers step off the line's marks, so the line's numbers below are placed against where they end up.
  clearSegmentLabelsOfMarks(nodes, H, anchors.plot, style.text);
  if (H) settleSidewaysNames(nodes, cfg.width);
  if (!H) {
    // Upright, the numbers of close lines are kept off one another as a line chart's are: a label hangs
    // `fontSize * 1.65` over its point, and one that cannot be placed clear is drawn where it hung (of a pair still
    // on each other after the de-collision the moved number goes, else the later line's: `unplaceableComboLabels`).
    const marks = new Map<string, number>();
    for (const n of nodes)
      if (n.kind === "text" && n.name?.startsWith("combo-label-")) marks.set(n.name, n.y + n.fontSize * 1.65);
    separatePointLabels(nodes, marks, style.fontSize, anchors.plot.y + anchors.plot.h, standingTexts(nodes));
    settleDipNumbers(nodes, style.background, anchors.plot.y + anchors.plot.h);
  }
  /**
   * ONE SPREAD OVER THE WHOLE GUTTER, replacing the column-only one.
   *
   * `layoutColumns` has already spread its own names down this strip and emitted
   * them, knowing nothing of the lines. Those nodes are removed and the strip is
   * laid out again with every name in it — columns from the anchors the base
   * exposes, lines from the points collected above. The result is a pitch that
   * accounts for all of them, which is what stops the global de-collision pass
   * having anything to do, which was the whole intent of the original spread.
   *
   * Only when there is something to add. With no upright lines this is skipped
   * entirely and the base's own nodes stand, so an ordinary column chart is
   * untouched — and so is a horizontal combo, whose line names sit on the plot.
   */
  // NOT WHEN THE SECONDARY AXIS IS IN THIS GUTTER TOO. The spread fills the
  // strip top to bottom, and the secondary tick numbers occupy the same two
  // points of x — so on a dual-axis or pareto chart the merged spread crosses
  // the whole strip and the yield below then deletes it. Measured: 34 overlaps
  // fixed, 335 tick numbers lost, and a comfortable 480x300 pareto left with
  // two. That is the wrong way round, so those charts keep the old arrangement
  // and their 30 pairs; the gutter there holds three families and wants a
  // design, not a third pass. THE OLD ARRANGEMENT IS THE LINE DRAWING ITS OWN
  // NAME ABOVE ITS LAST POINT, in the loop above, which it was not doing: the
  // loop handed every upright name to this spread and returned, so "keep the old
  // arrangement" kept nothing.
  //
  // AND THE OLD ARRANGEMENT STOPS WHERE ITS NAME HAS NOWHERE TO STAND. Drawing
  // the names again put 90 pairs of text over text back into the overlap sweep
  // (see `uprightNameSlot`), 31 of them on a ten-series dual-axis combo whose
  // strip holds ten names and no room. A name that is homeless takes the strip
  // to the spread after all — for that chart only, so the ticks it deletes are
  // the ones of a chart that had no room for them and its names — and where even
  // the spread has nothing to give, each homeless name shrinks into what room is
  // left.
  const { gutterExtras, homeless, spareExtras } = overlay;
  const spread = gutterExtras.length ? gutterExtras : homeless.length ? spareExtras : [];
  const spreadApplied =
    spread.length > 0 &&
    applyGutterSpread(nodes, plan.colCfg, style, decor, result.anchors, spread, spread === spareExtras);
  // No spread to be had, so each name without a place shrinks into the room there
  // is — down to the size below which no label in this engine is drawn — and is
  // left out only if there is none at that size either.
  if (!spreadApplied) for (const shrink of homeless) shrink();
  return result;
}
