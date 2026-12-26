/**
 * Chrome for the horizontal (bar) orientation of the column family: title,
 * legend, left category names and the bottom value axis. Split out of `column.ts`.
 */
import type { ChartConfig, ChartStyle, Decorations } from "../types";
import { extraLinesHeight, lineCount, textWidth, type SceneNode } from "../scene";
import { clipToWidth } from "../elements";
import { axisTickLabel } from "../format";
import { minOf, pushAll } from "../agg";
import {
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
  type Frame,
  type ValueScale,
} from "./frame";
import { legendEntriesFor, legendRow } from "./column-legend";

/** Chrome for horizontal (bar) orientation: title, legend, left category labels, bottom axis. */
export function horizontalChrome(
  cfg: ChartConfig,
  style: ChartStyle,
  decor: Decorations,
  frame: Frame,
  centers: number[],
  scale: ValueScale,
  qOf: (v: number) => number,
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
      if (t === 0) continue;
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
  if (decor.valueAxis) {
    // Same labeller as the vertical chrome: a bar chart's value axis is the same
    // tick strip rotated, so it earns the same step-derived precision and the
    // same unitless share branch (see axisTickLabel).
    const axisLabel = axisTickLabel(scale.ticks, scale.percent, cfg.numberFormat);
    // Rotating the axis rotates its crowding: the vertical strip's labels run
    // into each other when the font outgrows the tick SPACING, and this one's
    // when it outgrows the tick spacing measured the other way — as width. The
    // box is a fixed 48pt regardless, so nothing here was ever bound by the gap
    // it sits in. Bound by the gap, shrunk together so the axis reads at one
    // size, then clipped. At any font whose labels already fit between two
    // ticks this is `fs * 0.9` and nothing moves.
    const tickGap =
      scale.ticks.length > 1
        ? minOf(scale.ticks.slice(1).map((t, i) => Math.abs(qOf(t) - qOf(scale.ticks[i]))))
        : frame.w;
    const room = Math.max(1, tickGap - 2);
    /**
     * Where each label is DRAWN at a size: centred on its tick, the first and the
     * last kept on the canvas.
     *
     * The last tick sits at the plot's right edge, which is `fs * 0.8 + 2` from the
     * canvas when the chart reserves no totals strip, and the first sits at the
     * foot of a gutter that is 2pt wide when there are no category names — so a
     * centred label of four characters or more hung off the chart and the frame clip
     * made "4,0…" of 4,000, or "-100…" of -100,000. Moved by the overflow
     * (`onCanvas`), the way the gantt's timeline already moves its ends, and fitted
     * where it is moved TO: the nudge closes the gap the fit below had opened.
     */
    const inks = (f: number) => scale.ticks.map((t) => textWidth(axisLabel(t), f));
    const centresAt = (f: number) => {
      const w = inks(f);
      return scale.ticks.map((t, i) => onCanvas(frame.x + qOf(t), w[i] / 2, cfg.width));
    };
    const stripClears = (f: number) => labelsClear(centresAt(f), inks(f), 2);
    const tickFs = (() => {
      let f = fs * 0.9;
      while (f > MIN_LABEL_FS && (scale.ticks.some((t) => textWidth(axisLabel(t), f) > room) || !stripClears(f)))
        f -= 0.5;
      return f;
    })();
    const centres = centresAt(tickFs);
    // The loop floors rather than shrinking to nothing, so a gap this tight
    // leaves labels that still overlap — and a label too small to read is not
    // worth the collision. Dropped whole, gridlines kept, as on the other axes.
    const tickFits = scale.ticks.every((t) => textWidth(axisLabel(t), tickFs) <= room) && stripClears(tickFs);
    // …and only where the strip is not inside the TITLE. Sideways it hangs off
    // the foot of the plot, and `fitPlot` grows a squeezed plot up from that
    // foot, so on a 300x60 chart at 24pt the whole row of numbers was drawn
    // across the chart's own name.
    const stripClear = !printsOnTitle(cfg, style, frame.y + frame.h + 2);
    for (const [ti, t] of tickFits && stripClear ? scale.ticks.entries() : []) {
      nodes.push({
        kind: "text",
        x: centres[ti] - 24,
        y: frame.y + frame.h + 2,
        w: 48,
        // Top-anchored in the strip `horizontalValueAxisHeight` reserved, so a
        // label with a line break grows DOWN by the pitch of its further lines.
        h: fs * 1.4 + extraLinesHeight(lineCount(axisLabel(t)), tickFs),
        text: clipToWidth(axisLabel(t), tickFs, room),
        fontSize: tickFs,
        color: style.mutedText,
        align: "center",
        valign: "top",
        name: "value-axis",
      });
    }
  }
  if (decor.categoryAxis) {
    /**
     * One size for the whole axis, bounded by BOTH the row it names and the
     * gutter it sits in.
     *
     * The upright category axis was fitted to its slot width and this one — the
     * same axis rotated — was fitted to nothing at all: drawn at `fs` in a box
     * `fs * 1.5` tall, centred on its row. So once the font outgrew the row
     * pitch every name overlapped its neighbours (nine horizontal kinds at 18pt
     * on a 200x150 frame), and a name wider than the gutter ran back across the
     * bars it was naming, since `computeFrameHorizontal` caps that gutter at
     * 30% of the width however long the names are.
     *
     * Height first, then width, then clip — the two bounds are independent and
     * the smaller wins. Last resort as everywhere else: at any size where the
     * names already fit their row and their gutter this is `fs` and nothing
     * moves.
     */
    // Each row's own height, not the first gap's: the rows are unequal on a
    // date-spaced line, and a first gap of one day or of one year was taken for
    // all of them — see `categoryRooms`.
    // A name with a line break needs a row `LINE_PITCH` taller per further line, so
    // its row's ratio of box to font grows by that and a row too tight for it
    // gives the axis a smaller size, or drops it, the way any tight row does.
    // 1.5 for a name with none, exactly as before.
    const rowFs = categoryRooms(centers, frame.h, frame.y, frame.y + frame.h).map((h, i) =>
      bandFontSize(fs, h, 1.5 + extraLinesHeight(lineCount(cfg.data.categories[i]), 1)),
    );
    const gutter = Math.max(1, frame.x - 4);
    const catFs = (() => {
      // The largest size every row that can carry a name can carry. A row too
      // tight for one at any size is dropped by itself below; it does not take
      // the rest of the axis with it.
      const carried = rowFs.filter((f) => f > 0);
      let f = carried.length ? minOf(carried) : 0;
      while (f > MIN_LABEL_FS && cfg.data.categories.some((c) => textWidth(String(c ?? ""), f) > gutter))
        f = Math.max(MIN_LABEL_FS, f - 0.5);
      return f;
    })();
    // Zero means the rows cannot carry a legible name at any size, so the axis
    // is dropped whole rather than drawn at a size OOXML will not accept.
    if (catFs > 0)
      cfg.data.categories.forEach((cat, i) => {
        if (!(rowFs[i] > 0)) return;
        // Centred on its row, so a name with a line break grows both ways by
        // half of the pitch of its further lines.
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
  // Gated by the SAME predicate the reservation uses — see `horizontalLegendFits`.
  // Gating one without the other is the bug this repo has now written twice.
  // `legendLabelsFor`, not `cfg.data.series.length`, because a combo's lines are
  // not in this config at all — see `Decorations.legendAlso`. A one-column combo
  // with one line has a single series HERE and two on the chart, and the old
  // count sent it away with no legend for either.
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

/**
 * The zero baseline of a sideways chart: a vertical line at `x`, the whole height
 * of the plot. (`baselineNode` in `frame.ts` is the upright one.)
 */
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
