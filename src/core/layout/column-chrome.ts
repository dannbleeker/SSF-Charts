/**
 * Chrome for the horizontal (bar) orientation of the column family: title, legend, left category names and the bottom
 * value axis. Split out of `column.ts`.
 */
import type { ChartConfig, ChartStyle, Decorations } from "../types";
import { extraLinesHeight, lineCount, textWidth, type SceneNode } from "../scene";
import { clipToWidth } from "../elements";
import { axisTickLabel } from "../format";
import { maxOf, minOf, pushAll } from "../agg";
import {
  DATAMARK_LENGTH,
  MIN_LABEL_FS,
  bandFontSize,
  categoryRooms,
  chromeNodes,
  horizontalLegendFits,
  labelsClear,
  legendLabelsFor,
  onCanvas,
  printsOnTitle,
  sidewaysLegendX,
  titleHeight,
  valueAxisTicks,
  type Frame,
  type ValueScale,
} from "./frame";
import { legendEntriesFor, legendRow } from "./column-legend";

/** The height of the ink of a strip of axis labels: that of its tallest. */
const stripHeight = (labels: string[], fs: number): number =>
  fs * 1.21 + extraLinesHeight(Math.max(1, maxOf(labels.map(lineCount))), fs);

/** The value axis under a sideways plot: its numbers, with the dashes of a datamark axis over them. */
function sidewaysValueAxis(
  cfg: ChartConfig,
  style: ChartStyle,
  decor: Decorations,
  frame: Frame,
  scale: ValueScale,
  qOf: (v: number) => number,
): SceneNode[] {
  const nodes: SceneNode[] = [];
  const fs = style.fontSize;
  const { marks, ticks } = valueAxisTicks(decor, scale);
  if (marks)
    for (const t of ticks) {
      const x = frame.x + qOf(t);
      nodes.push({
        kind: "line",
        x1: x,
        y1: frame.y + frame.h,
        x2: x,
        y2: frame.y + frame.h + DATAMARK_LENGTH,
        stroke: style.axis,
        strokeWidth: 1,
        name: "datamark",
      });
    }
  // Same labeller as the vertical chrome: a bar chart's value axis is the same tick strip rotated (see
  // axisTickLabel). Rotating it rotates its crowding too: the labels run into each other when the font outgrows the
  // tick spacing measured as width. So the size is bound by the gap, shrunk together so the axis reads at one size,
  // then clipped; at any font whose labels already fit between two ticks this is `fs * 0.9` and nothing moves.
  const axisLabel = axisTickLabel(ticks, scale.percent, cfg.numberFormat);
  const tickGap = ticks.length > 1 ? minOf(ticks.slice(1).map((t, i) => Math.abs(qOf(t) - qOf(ticks[i])))) : frame.w;
  const room = Math.max(1, tickGap - 2);
  /**
   * Where each label is DRAWN at a size: centred on its tick, the first and the last kept on the canvas. The last
   * tick sits close to the plot's right edge, and the first at the foot of a gutter that can be 2pt wide, so a
   * centred label of four characters or more would hang off the chart and be cut by the frame clip. Moved by the
   * overflow (`onCanvas`), and fitted where it is moved TO: the nudge closes the gap the fit below had opened.
   */
  const inks = (f: number) => ticks.map((t) => textWidth(axisLabel(t), f));
  const centresAt = (f: number) => {
    const w = inks(f);
    return ticks.map((t, i) => onCanvas(frame.x + qOf(t), w[i] / 2, cfg.width));
  };
  const stripClears = (f: number) => labelsClear(centresAt(f), inks(f), 2);
  const tickFs = (() => {
    let f = fs * 0.9;
    while (f > MIN_LABEL_FS && (ticks.some((t) => textWidth(axisLabel(t), f) > room) || !stripClears(f))) f -= 0.5;
    return f;
  })();
  const centres = centresAt(tickFs);
  // The loop floors rather than shrinking to nothing, so a gap this tight leaves labels that still overlap, and a
  // label too small to read is not worth the collision. Dropped whole, gridlines kept, as on the other axes.
  const tickFits = ticks.every((t) => textWidth(axisLabel(t), tickFs) <= room) && stripClears(tickFs);
  // …and only where the strip is not inside the TITLE: sideways it hangs off the foot of the plot, and `fitPlot`
  // grows a squeezed plot up from that foot.
  // Nor past the foot of a chart too low for it, where the next panel's name stands.
  const foot = frame.y + frame.h + (marks ? DATAMARK_LENGTH : 0) + 2;
  const stripClear = !printsOnTitle(cfg, style, foot) && foot + stripHeight(ticks.map(axisLabel), tickFs) <= cfg.height;
  for (const [ti, t] of tickFits && stripClear ? ticks.entries() : []) {
    nodes.push({
      kind: "text",
      x: centres[ti] - 24,
      y: foot,
      w: 48,
      // Top-anchored in the strip `horizontalValueAxisHeight` reserved, so a label with a line break grows DOWN.
      h: fs * 1.4 + extraLinesHeight(lineCount(axisLabel(t)), tickFs),
      text: clipToWidth(axisLabel(t), tickFs, room),
      fontSize: tickFs,
      color: style.mutedText,
      align: "center",
      valign: "top",
      name: "value-axis",
    });
  }
  return nodes;
}

/**
 * The rows that carry a name: those with room for one, and of a tight cluster on a date-spaced line each whose name
 * stands clear of every row already named and on the canvas, so a cluster is not left with no name at all. `heights`
 * is each name's box, a further line making it taller.
 */
function namedRows(
  rowFs: readonly number[],
  centers: readonly number[],
  heights: readonly number[],
  canvasH: number,
): boolean[] {
  const named = rowFs.map((f) => f > 0);
  const at = named.flatMap((done, i) => (done ? [i] : []));
  named.forEach((done, i) => {
    const y = centers[i];
    const half = heights[i] / 2;
    if (done || y - half < 0 || y + half > canvasH) return;
    if (!at.every((j) => Math.abs(centers[j] - y) >= half + heights[j] / 2)) return;
    named[i] = true;
    at.push(i);
  });
  return named;
}

/** Chrome for horizontal (bar) orientation: title, legend, left category labels, bottom axis. */
export function horizontalChrome(
  cfg: ChartConfig,
  style: ChartStyle,
  decor: Decorations,
  frame: Frame,
  centers: number[],
  scale: ValueScale,
  qOf: (v: number) => number,
  zeroLine = true,
): SceneNode[] {
  const nodes: SceneNode[] = chromeNodes(
    cfg,
    style,
    { ...decor, categoryAxis: false, valueAxis: false, gridlines: false },
    frame,
    centers,
  );
  const fs = style.fontSize;
  if (decor.gridlines) {
    for (const t of scale.ticks) {
      if (t === 0 && zeroLine) continue;
      const x = frame.x + qOf(t);
      nodes.push({
        kind: "line",
        x1: x,
        y1: frame.y,
        x2: x,
        y2: frame.y + frame.h,
        stroke: style.gridline,
        strokeWidth: 0.75,
        name: "gridline",
      });
    }
  }
  if (decor.valueAxis) pushAll(nodes, sidewaysValueAxis(cfg, style, decor, frame, scale, qOf));
  if (decor.categoryAxis) {
    /**
     * One size for the whole axis, bounded by BOTH the row it names and the gutter it sits in. Height first, then
     * width, then clip: the two bounds are independent and the smaller wins. Once the font outgrows the row pitch the
     * names would overlap, and a name wider than the gutter (`computeFrameHorizontal` caps it at 30% of the width)
     * would run back across the bars. At any size where the names already fit this is `fs` and nothing moves.
     */
    // Each row's own height, not the first gap's: the rows are unequal on a date-spaced line (see `categoryRooms`). A
    // name with a line break needs a row `LINE_PITCH` taller per further line, so its row's ratio of box to font grows
    // by that; 1.5 for a name with none.
    const rowFs = categoryRooms(centers, frame.h, frame.y, frame.y + frame.h).map((h, i) =>
      bandFontSize(fs, h, 1.5 + extraLinesHeight(lineCount(cfg.data.categories[i]), 1)),
    );
    const gutter = Math.max(1, frame.x - 4);
    const catFs = (() => {
      // The largest size every row that can carry a name can carry. A row too tight for one at any size is dropped by
      // itself below; it does not take the rest of the axis with it.
      const carried = rowFs.filter((f) => f > 0);
      let f = carried.length ? minOf(carried) : 0;
      while (f > MIN_LABEL_FS && cfg.data.categories.some((c) => textWidth(String(c ?? ""), f) > gutter))
        f = Math.max(MIN_LABEL_FS, f - 0.5);
      return f;
    })();
    // Zero means the rows cannot carry a legible name at any size, so the axis is dropped whole rather than drawn at a
    // size OOXML will not accept.
    const heights = cfg.data.categories.map((cat) => catFs * 1.5 + extraLinesHeight(lineCount(cat), catFs));
    const named = catFs > 0 ? namedRows(rowFs, centers, heights, cfg.height) : [];
    if (catFs > 0)
      cfg.data.categories.forEach((cat, i) => {
        if (!named[i]) return;
        // Centred on its row, so a name with a line break grows both ways by half of the pitch of its further lines.
        const grow = extraLinesHeight(lineCount(cat), catFs);
        nodes.push({
          kind: "text",
          x: 0,
          y: centers[i] - catFs * 0.75 - grow / 2,
          w: gutter,
          h: catFs * 1.5 + grow,
          text: clipToWidth(String(cat ?? ""), catFs, gutter),
          fontSize: catFs,
          color: style.text,
          align: "right",
          valign: "middle",
          name: `category-${i}`,
        });
      });
  }
  // Gated by the SAME predicate the reservation uses (`horizontalLegendFits`): gating one without the other is a bug
  // this repo has written before. `legendLabelsFor`, not `cfg.data.series.length`, because a combo's lines are not in
  // this config at all (see `Decorations.legendAlso`).
  if (decor.seriesLabels && legendLabelsFor(cfg, decor).length > 1 && horizontalLegendFits(cfg, style, decor)) {
    pushAll(
      nodes,
      legendRow(cfg, style, sidewaysLegendX(cfg, style, frame.x), titleHeight(cfg, style) + 2, {
        maxX: cfg.width - 4,
        entries: legendEntriesFor(cfg, style, decor),
      }),
    );
  }
  return nodes;
}

/** The zero baseline of a sideways chart: a vertical line at `x`, the whole height of the plot. */
export function sidewaysBaselineNode(frame: Frame, x: number, style: ChartStyle): SceneNode {
  return {
    kind: "line",
    x1: x,
    y1: frame.y,
    x2: x,
    y2: frame.y + frame.h,
    stroke: style.axis,
    strokeWidth: 1,
    name: "baseline",
  };
}
