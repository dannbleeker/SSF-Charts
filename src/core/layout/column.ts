import type { ChartConfig, ChartStyle, Decorations, LayoutAnchors } from "../types";
import { contrastInk, textWidth, type SceneNode } from "../scene";
import { authoredDecimals, formatNumber, formatPercent, niceTicks, resolveFormat, segmentLabel } from "../format";
import { seriesColor } from "../style";
import {
  titleInkBottom,
  aboveMarkFontSize,
  baselineNode,
  bandFontSize,
  breakMarkerNodes,
  chromeNodes,
  computeFrame,
  computeFrameHorizontal,
  logFloor,
  pointLabelText,
  roomForEnds,
  valueScale,
  MIN_LABEL_FS,
  type Frame,
  type ValueScale,
} from "./frame";
import { columnHasData, columnNegativeTotal, columnPositiveTotal, columnSignedTotal } from "./totals";
import { maxOf, minOf } from "../agg";
import { horizontalChrome } from "./column-chrome";
import { markPaint } from "./column-legend";
import { dotLabel } from "./column-dots";
import { clusteredTopValue, grandTotalNode, sideTotalNode, sidewaysTotals, totalEnds } from "./column-totals";
import { seriesLabelNodes, unmarkedAnchor } from "./column-names";

// The combo and the helpers other layouts import live in their own modules now;
// everything that was exported from here still is.
export { layoutCombo } from "./column-combo";
export { horizontalChrome } from "./column-chrome";
export { legendEntriesFor, legendRow, type LegendEntry } from "./column-legend";
export { clusteredTopValue } from "./column-totals";
export { namesWithoutMark, seriesLabelNodes, type GutterName } from "./column-names";
export { horizontalNameY, uprightNameY, uprightNameSlot } from "./combo-names";

export interface LayoutResult {
  nodes: SceneNode[];
  anchors: LayoutAnchors;
}

/** Minimum segment thickness (relative to font size) before its label is hidden. */
const LABEL_FIT = 1.25;

/**
 * Where a bar sits and how thick it is — the geometry every late block in
 * `layoutColumns` needs and nothing else about the chart.
 *
 * A NARROW BUNDLE, not a context object. The alternative measured on
 * `layoutScatter` — one bag holding cfg, style, decor, the frame, both scales and
 * the font size — served a single caller fully and eight others at two to five of
 * nine fields while they each still needed three to seven arguments besides. This
 * holds five fields and every consumer uses all five.
 *
 * `H` rides along because the orientation decides what "thickness" means: in a
 * horizontal chart the category runs down y and the value along x, and every
 * consumer has to branch on it. Passing it separately would put the same boolean
 * beside the same four fields at every call site.
 */
interface ColumnGeom {
  /** Horizontal (bar) orientation: categories down y, values along x. */
  H: boolean;
  frame: Frame;
  /** Centre of each category slot, along the category axis. */
  centers: number[];
  /** Column thickness across the category axis. */
  colThick: number;
  /** Value to a distance along the value axis, clamped to the plot. */
  qOf: (v: number) => number;
}

/**
 * Connector lines between adjacent stacked columns: one per segment boundary, so
 * the development of each segment is easy to follow.
 *
 * The `decor.connectors && stacked && nStacks === 1` gate stays at the call site:
 * two of those three are facts about the DATA's shape rather than about drawing a
 * connector, and reading them beside the other late blocks' gates is what makes
 * the tail of that function legible.
 */
function connectorNodes(
  posBounds: readonly (number[] | undefined)[],
  negBounds: readonly (number[] | undefined)[],
  n: number,
  geom: ColumnGeom,
  style: ChartStyle,
): SceneNode[] {
  const out: SceneNode[] = [];
  const { H, frame, centers, colThick, qOf } = geom;
  const edge = (c: number, q: number, side: 1 | -1) =>
    H
      ? { x: frame.x + q, y: centers[c] + (side * colThick) / 2 }
      : { x: centers[c] + (side * colThick) / 2, y: frame.y + frame.h - q };
  for (let c = 0; c < n - 1; c++) {
    for (const bounds of [posBounds, negBounds]) {
      const a = bounds[c] ?? [];
      const b = bounds[c + 1] ?? [];
      // Sparse by series: only join a boundary that exists on both columns.
      for (let i = 0; i < Math.max(a.length, b.length); i++) {
        if (a[i] == null || b[i] == null) continue;
        const p1 = edge(c, qOf(a[i]), 1);
        const p2 = edge(c + 1, qOf(b[i]), -1);
        out.push({
          kind: "line",
          x1: p1.x,
          y1: p1.y,
          x2: p2.x,
          y2: p2.y,
          stroke: style.mutedText,
          strokeWidth: 0.75,
          name: `connector-${c}-${i}${bounds === negBounds ? "n" : ""}`,
        });
      }
    }
  }
  return out;
}

/**
 * Stacked / clustered / 100% column charts — and, following think-cell's
 * "a bar chart is a rotated column chart" model, the same layouts in
 * horizontal orientation when cfg.horizontal is set.
 */
export function layoutColumns(cfg: ChartConfig, style: ChartStyle, decor: Decorations): LayoutResult {
  const { data, kind } = cfg;
  const n = data.categories.length;
  const stacked = kind !== "clustered";
  const pct = kind === "stacked100";
  const H = !!cfg.horizontal;
  // Clustered-stacked: series carry stack indices (blank datasheet rows).
  const stackIds = [...new Set(data.series.map((s) => s.stack ?? 0))].sort((a, b) => a - b);
  const nStacks = stacked && !pct ? stackIds.length : 1;
  const stackPos = new Map(stackIds.map((id, i) => [id, i]));

  const fs = style.fontSize;

  const posTotals = data.categories.map((_, c) => columnPositiveTotal(data.series, c));
  const negTotals = data.categories.map((_, c) => columnNegativeTotal(data.series, c));
  const signedTotals = data.categories.map((_, c) => columnSignedTotal(data.series, c));
  // Per-category denominator for 100% charts (think-cell's "100%=" row).
  const denominators = data.categories.map((_, c) => {
    const d = data.hundredPercent?.[c];
    if (d != null && d > 0) return d;
    // An all-negative category has no positive total; normalise against the
    // negative magnitude so its segments fill down to -100% instead of
    // collapsing to zero (v / 0).
    return posTotals[c] > 0 ? posTotals[c] : -negTotals[c];
  });
  const fmt = resolveFormat(
    [...data.series.flatMap((s) => s.values.filter((v): v is number => v != null)), ...signedTotals],
    cfg.numberFormat,
  );

  // Per-stack totals (clustered-stacked scales to the tallest single stack).
  const stackPosTotals = (c: number, id: number) =>
    data.series.reduce((a, s) => a + ((s.stack ?? 0) === id ? Math.max(0, s.values[c] ?? 0) : 0), 0);
  const stackNegTotals = (c: number, id: number) =>
    data.series.reduce((a, s) => a + ((s.stack ?? 0) === id ? Math.min(0, s.values[c] ?? 0) : 0), 0);

  const allValues = data.series.flatMap((s) => s.values.filter((v): v is number => v != null));
  const logOn = !stacked && !H && !!cfg.logScale;
  let dataMin: number, dataMax: number;
  if (pct) {
    dataMin = 0;
    dataMax = 1;
  } else if (stacked && nStacks > 1) {
    // Folded, not spread: this array is categories x stacks (up to 4096 x 256),
    // which overflows the argument list and throws RangeError. The sibling
    // branches below spread at most MAX_CATEGORIES or MAX_SERIES values, so they
    // stay safe as-is.
    dataMin = minOf(
      data.categories.flatMap((_, c) => stackIds.map((id) => stackNegTotals(c, id))),
      0,
    );
    dataMax = maxOf(
      data.categories.flatMap((_, c) => stackIds.map((id) => stackPosTotals(c, id))),
      0,
    );
  } else if (stacked) {
    dataMin = Math.min(0, ...negTotals);
    dataMax = Math.max(0, ...posTotals);
  } else {
    dataMin = minOf(allValues, 0);
    dataMax = maxOf(allValues, 0);
  }
  // 100% charts: negatives are shares below the zero line. The axis drops to
  // the most-negative column share (0 when all data is positive → unchanged).
  const pctNegMin = pct
    ? Math.min(0, ...data.categories.map((_, c) => (denominators[c] > 0 ? negTotals[c] / denominators[c] : 0)))
    : 0;
  // …and the ceiling is not always 100%. An authored "100% =" denominator can be
  // SMALLER than the column it normalises — a multi-select survey ("100% = 500
  // respondents", answers totalling 180%), or a typo. Pinning max at 1 painted
  // those segments outside the plot and outside the chart frame; `waffle` already
  // handles the same input. Left at exactly 1 whenever no column overflows, so
  // every well-formed 100% chart is untouched.
  const pctPosMax = pct
    ? Math.max(1, ...data.categories.map((_, c) => (denominators[c] > 0 ? posTotals[c] / denominators[c] : 0)))
    : 1;
  // A function of the frame, because the frame needs it: the value-axis column is
  // sized from the ticks this prints (`computeFrame`), and the scale maps onto the
  // plot the column leaves. Asked twice — against the frame at the usual column
  // width, then against the one it settles on — and the ticks are the same on both.
  const scaleOf = (f: Frame): ValueScale =>
    pct
      ? {
          min: pctNegMin,
          max: pctPosMax,
          percent: true,
          // Clamped to the domain, the way valueScale already filters its own:
          // niceTicks rounds OUTWARD, so it returned ticks below pctNegMin, and
          // toY mapped those past the plot — a gridline at y=301.6 on a 300pt
          // canvas, with its label sitting on the category row.
          ticks:
            pctNegMin < 0 || pctPosMax > 1
              ? niceTicks(pctNegMin, pctPosMax, 5).filter((t) => t >= pctNegMin - 1e-9 && t <= pctPosMax + 1e-9)
              : [0, 0.25, 0.5, 0.75, 1],
          toY: (v: number) => f.y + f.h - ((v - pctNegMin) / (pctPosMax - pctNegMin)) * f.h,
        }
      : valueScale(
          f,
          logOn ? logFloor(allValues, dataMin) : dataMin,
          dataMax,
          cfg.scale,
          H ? undefined : cfg.axisBreak,
          logOn,
        );

  const vframe = H
    ? null
    : computeFrame(cfg, style, decor, decor.seriesLabels ? data.series.map((s) => s.name) : [], scaleOf);
  const frame0 = H ? computeFrameHorizontal(cfg, style, decor) : vframe!.frame;

  // Category slots run along x (vertical) or y (horizontal).
  const catStart = H ? frame0.y : frame0.x;
  const catLen = H ? frame0.h : frame0.w;
  const slotLen = catLen / Math.max(1, n);
  // Excel-style gap width: gap between columns as a % of column width.
  // Default 50 reproduces think-cell's 2/3-of-slot columns.
  const gapWidth = Math.max(0, Math.min(500, cfg.gapWidth ?? 50));
  const colThick = slotLen / (1 + gapWidth / 100);
  // Excel-style clustered overlap (−100…100): fraction each bar overlaps its
  // neighbour. 0 = edge to edge (the historical default).
  const overlapFrac = Math.max(-100, Math.min(100, cfg.overlap ?? 0)) / 100;
  const centers = Array.from({ length: n }, (_, i) => catStart + slotLen * (i + 0.5));

  // Sideways, the totals stand past the ends of the bars, in the strip the frame
  // leaves beside the plot — which gives up the width they ask for (`roomForEnds`).
  // The rows run down y, so the slots above stand whatever the plot's width.
  const sideTotals =
    H && decor.totals && !pct ? sidewaysTotals(cfg, fmt, stacked, stackIds, fs, centers, slotLen, colThick) : [];
  const frame = sideTotals.length ? roomForEnds(cfg, frame0, totalEnds(sideTotals.flat(), scaleOf(frame0))) : frame0;
  const scale: ValueScale = scaleOf(frame);

  // Value coordinate: distance along the value axis from the scale minimum.
  // Vertical charts route through toY so axis breaks apply; horizontal stays linear.
  //
  // CLAMPED either way. `toY` clips to the plot and says why (frame.ts: "every
  // charting tool draws a value above the axis maximum as a bar reaching the top
  // of the plot"), so the vertical branch inherited that and the horizontal one
  // — its own linear map — did not. Pin the axis to 0–100 on revenue data, which
  // the pane invites since "Axis scale min / max" are free-text boxes, and the
  // same config that draws a full-height bar upright drew a 30,128pt one
  // sideways: off the slide, and past the OOXML coordinate limit that makes
  // PowerPoint offer to repair the file.
  const valLen = H ? frame.w : frame.h;
  const qOf = H
    ? (v: number) => Math.max(0, Math.min(valLen, ((v - scale.min) / (scale.max - scale.min || 1)) * valLen))
    : (v: number) => frame.y + frame.h - scale.toY(v);
  /** Rect spanning [v0, v1] on the value axis at category position/thickness. */
  const segRect = (catPos: number, thick: number, v0: number, v1: number) => {
    const q0 = Math.min(qOf(v0), qOf(v1));
    const q1 = Math.max(qOf(v0), qOf(v1));
    return H
      ? { x: frame.x + q0, y: catPos - thick / 2, w: q1 - q0, h: thick }
      : { x: catPos - thick / 2, y: frame.y + frame.h - q1, w: thick, h: q1 - q0 };
  };

  const nodes: SceneNode[] = H
    ? horizontalChrome(cfg, style, decor, frame, centers, scale, qOf)
    : chromeNodes(cfg, style, decor, frame, centers, scale);
  const zeroQ = qOf(0);
  const y0 = H ? frame.x + zeroQ : frame.y + frame.h - zeroQ;
  const dots = { sideways: H, canvasW: cfg.width, series: data.series, frame, qOf, baseline: y0, color: style.text };
  const columnTop: number[] = [];
  /**
   * The DATA value `columnTop` is drawn at, per category.
   *
   * The pixel anchor and the number a decoration prints have to describe the
   * same mark, and on a clustered chart they did not: `columnValue` published
   * the SUM of every series while `columnTop` is the tallest single bar, which
   * is drawn nowhere near it. Its sibling `seriesLevels` was fixed for exactly
   * this ("clustered, each bar stands on the baseline") and this one was not
   * swept with it.
   */
  const drawnTopValue: number[] = [];
  const seriesLevels: number[][] = [];
  /** Segment mid-position of the last category per series, for series labels. */
  const lastSegMid: (number | null)[] = data.series.map(() => null);
  /** Cumulative segment boundaries per column (value units), for connectors. */
  const posBounds: number[][] = [];
  const negBounds: number[][] = [];

  for (let c = 0; c < n; c++) {
    // Running positive/negative levels per stack group (value units).
    const ups = stackIds.map(() => 0);
    const downs = stackIds.map(() => 0);
    const levels: number[] = data.series.map(() => 0);
    const stackThick = colThick / nStacks;
    // Clustered bars fill the column; overlap widens each bar and shrinks the
    // stride so they overlap (or gap). At overlap 0 this is colThick / nBars.
    const nBars = Math.max(1, data.series.length);
    const barW = stacked ? stackThick : colThick / (1 + (nBars - 1) * (1 - overlapFrac));
    const barStep = stacked ? stackThick : barW * (1 - overlapFrac);
    const barThick = barW;
    // From a mark's centre line to its nearest neighbour's along the category axis:
    // the next bar of the cluster, or the next category's — whichever is nearer,
    // since the first bar of a cluster has the category gap above it and the others
    // have a bar. A lone bar per category has the whole slot.
    const dotPitch = nBars > 1 ? Math.min(barStep, slotLen - (nBars - 1) * barStep) : slotLen;
    /**
     * A bar's drawn thickness, after the 1pt gap that separates it from its
     * neighbour.
     *
     * That gap is chrome, and a bar too thin to pay for it went NEGATIVE:
     * `barThick - 1` is -0.3 for a clustered chart 14 points wide, or one 12x9,
     * and a negative-width rect is not a thin bar — SVG drops it and PowerPoint
     * clamps it to a sliver, so the chart loses its bars entirely while every
     * label around them still says what they are worth.
     *
     * The gap yields instead, down to half the bar. Identical for any bar 2pt or
     * wider, which is every chart at a sane size.
     */
    const withGap = (t: number) => Math.max(t * 0.5, t - 1);
    // think-cell's Segment Order: stacking order within this column.
    const order = data.series.map((_, i) => i);
    if (cfg.segmentOrder === "reverse") order.reverse();
    else if (cfg.segmentOrder === "ascending" || cfg.segmentOrder === "descending") {
      const sign = cfg.segmentOrder === "ascending" ? 1 : -1;
      order.sort((a, b) => sign * ((data.series[a].values[c] ?? 0) - (data.series[b].values[c] ?? 0)));
    }

    order.forEach((si, position) => {
      const s = data.series[si];
      const raw = s.values[c];
      let v = raw ?? 0;
      if (pct) v = denominators[c] > 0 ? v / denominators[c] : 0;
      let r: { x: number; y: number; w: number; h: number } | null = null;
      const fill = seriesColor(style, si, s.colors?.[c] ?? s.color);

      const sp = stackPos.get(s.stack ?? 0) ?? 0;
      // The `!H` that used to be here forced every clustered chart back to
      // plain rectangles the moment the rotation toggle went on — and a
      // Cleveland dot plot and a dumbbell range chart are NORMALLY horizontal,
      // which is the whole point of them: long category labels run down the
      // left. `barStyle: "range"` sideways gave two full-length bars from zero
      // instead of dot–line–dot, so the connector carrying the entire meaning
      // was gone and the endpoints read as two independent magnitudes. Stacked
      // is still excluded, because a stack has no single point to mark.
      const barStyle = stacked ? "bar" : (decor.barStyle ?? "bar");
      /**
       * A MEASURED ZERO IS A POINT; A ZERO-HEIGHT BAR IS NOTHING TO DRAW.
       *
       * `v !== 0` is right for a rectangle — a bar of no height is invisible
       * whether or not it is emitted, so skipping it costs nothing. It is wrong
       * for a DOT or a LOLLIPOP, where the mark is a point AT the value and
       * zero is an ordinary place on the axis.
       *
       * Measured 2026-09-28, `[10, 0, 30]` against `[10, null, 30]` at
       * `barStyle: "dot"` and `"lollipop"`: both produced the identical scene
       * for category 1 — the axis heading and nothing else. No dot, no stem, no
       * label. So a zero somebody measured and a cell nobody filled in were
       * indistinguishable on the chart, which is this repo's blank-is-not-zero
       * rule pointing the other way: the harm there is inventing data, the harm
       * here is silently discarding it.
       *
       * `raw != null` still carries the blank, and stacked still forces "bar",
       * so a stack's zero segment is unaffected.
       */
      const marksAPoint = barStyle === "dot" || barStyle === "lollipop";
      if (raw != null && (v !== 0 || marksAPoint)) {
        if (stacked) {
          const catPos = nStacks > 1 ? centers[c] - colThick / 2 + (sp + 0.5) * stackThick : centers[c];
          const thick = nStacks > 1 ? withGap(stackThick) : colThick;
          if (v >= 0) {
            r = segRect(catPos, thick, ups[sp], ups[sp] + v);
            ups[sp] += v;
            // Key the boundary by SERIES, not push order: a zero/null segment
            // pushes nothing, which used to shift every later boundary down an
            // index and join mismatched series between columns.
            if (nStacks === 1) (posBounds[c] ??= [])[si] = ups[sp];
          } else {
            r = segRect(catPos, thick, downs[sp] + v, downs[sp]);
            downs[sp] += v;
            if (nStacks === 1) (negBounds[c] ??= [])[si] = downs[sp];
          }
        } else {
          const pos = centers[c] - colThick / 2 + barW / 2 + position * barStep;
          r = segRect(pos, withGap(barThick), 0, v);
        }
      }
      // Where THIS series' mark tops out, in value units — what a level-anchored
      // decoration (difference arrow, callout) points at. Stacked, that is the
      // cumulative level; clustered, each bar stands on the baseline, so it is
      // the bar's own value. Publishing the cumulative sum for clustered too left
      // it 0 for every series (ups/downs only advance in the stacked branch), so
      // the arrow silently collapsed onto the axis instead of the bar top.
      levels[si] = stacked ? ups[sp] + downs[sp] : v;
      if (!r) {
        // No mark in the last column does not mean no name — see `unmarkedAnchor`.
        if (c === n - 1) lastSegMid[si] = unmarkedAnchor(s, fill, H, frame, qOf, stacked ? ups[sp] : 0);
        return;
      }

      if (barStyle !== "bar") {
        // Lollipop / dot / dumbbell-range rendering for clustered charts:
        // the value point is a dot; lollipops add a stem from the baseline;
        // range connects the two series' dots with a line (drawn once).
        // Two coordinates rather than an x and a y: `cross` is the position on
        // the CATEGORY axis (a bar's x on a column chart, its y on a bar) and
        // `val` is the position on the VALUE axis. The rest of the block places
        // marks in those terms and maps them once, which is what lets the same
        // dot, stem and connector serve both orientations.
        const cross = barStyle === "range" ? centers[c] : H ? r.y + r.h / 2 : r.x + r.w / 2;
        const val = H ? (v >= 0 ? r.x + r.w : r.x) : v >= 0 ? r.y : r.y + r.h;
        const dotR = 4;
        /** A line along the value axis, at `cross` on the category axis. */
        const alongValue = (v1: number, v2: number) =>
          H ? { x1: v1, y1: cross, x2: v2, y2: cross } : { x1: cross, y1: v1, x2: cross, y2: v2 };
        if (barStyle === "lollipop") {
          nodes.push({
            kind: "line",
            // `y0` is the baseline in whichever direction the value axis runs.
            ...alongValue(y0, val),
            stroke: fill,
            strokeWidth: 1.5,
            name: `stem-${si}-${c}`,
          });
        }
        if (barStyle === "range" && si === 1 && data.series[0].values[c] != null) {
          const other = H
            ? frame.x + qOf(data.series[0].values[c]!)
            : frame.y + frame.h - qOf(data.series[0].values[c]!);
          nodes.push({
            kind: "line",
            ...alongValue(other, val),
            stroke: style.mutedText,
            strokeWidth: 1.5,
            name: `range-${c}`,
          });
        }
        nodes.push({
          kind: "ellipse",
          cx: H ? val : cross,
          cy: H ? cross : val,
          rx: dotR,
          ry: dotR,
          fill,
          stroke: style.background,
          strokeWidth: 1,
          name: `seg-${si}-${c}`,
        });
        if (c === n - 1) lastSegMid[si] = H ? cross : val;
        if (decor.segmentLabels) {
          // The label-content dropdown reaches a dot as it reaches a bar; this
          // printed `formatNumber` whatever it said, like the sideways line did.
          const label = pointLabelText(decor, raw!, s.name, data.categories[c], fmt);
          /**
           * BOUND BY THE ROW, sideways — the bound every other horizontal label
           * in this file got and this one did not.
           *
           * The label is centred on its dot in a box `fs * 1.4` tall. Turned
           * sideways that box sits on the category's row, so once the font
           * outgrows the row the labels of adjacent categories are drawn through
           * each other and the last one is drawn off the foot of the chart —
           * 5.4pt below a 300x60 lollipop at 18pt, and the same on three other
           * frames. Upright the label sits BESIDE its dot with the next category
           * a column away, so nothing there wants this and `fs` stands.
           *
           * Dropped rather than clamped past the floor: `bandFontSize` answers 0
           * below `MIN_LABEL_FS`, and a two-point number over a dot is ink, not
           * a value anyone can read.
           */
          const dotFs = H ? bandFontSize(fs, r.h, 1.4) : fs;
          if (dotFs > 0)
            nodes.push({
              kind: "text",
              // Beside the dot along the value axis, centred on it across — and on
              // the other side of it when the canvas ends first, which a dot at the
              // scale maximum always meets; sideways, lifted off its own stem or
              // connector (see `dotLabel`).
              ...dotLabel(dots, label, dotFs, barStyle, si, c, val, cross, dotR, dotPitch),
              name: `label-${si}-${c}`,
            });
        }
        return;
      }

      // Transparent "no-fill" segment: it still occupies the stack (the level
      // was already advanced) but draws nothing, floating the segments above.
      if (fill === "transparent") return;
      const seg = markPaint(style, fill, s, style.background, stacked ? 0.75 : 0);
      nodes.push({
        kind: "rect",
        ...r,
        fill: seg.fill,
        stroke: seg.stroke,
        strokeWidth: seg.strokeWidth,
        pattern: seg.pattern,
        name: `seg-${si}-${c}`,
      });
      if (c === n - 1) lastSegMid[si] = H ? r.x + r.w : r.y + r.h / 2;

      if (decor.segmentLabels) {
        // think-cell's label-content dropdown: value / % / series / category.
        const label = segmentLabel(decor.labelContent ?? (pct ? ["percent"] : ["value"]), {
          value: raw!,
          /**
           * SIGNED, because the segment is drawn signed.
           *
           * `Math.max(0, raw!)` sent every negative segment's fraction to 0, so
           * a returns row of -25 against a positive total of 100 was DRAWN at a
           * quarter of the stack's height and labelled "0%". The picture was
           * right and the caption said the outflow never happened.
           *
           * `posTotals[c]` stays the denominator: it is the height the stack
           * actually reaches, so -25/100 is exactly the share the eye measures
           * off the drawing. The clamp belongs to geometry, where a negative
           * must not shorten the positive stack — it had no business reaching a
           * label, which is the same split `columnHasData` makes for totals.
           */
          fraction: pct ? v : posTotals[c] > 0 ? raw! / posTotals[c] : null,
          series: s.name,
          category: data.categories[c],
          fmt,
          // An authored decimals count reaches the value axis through
          // `resolveAxisFormat` and has to reach these too, or a 100% chart
          // labels its axis "25.0%" and its segments "33%" — see `segmentLabel`.
          percentDecimals: authoredDecimals(cfg.numberFormat),
        });
        const along = H ? r.w : r.h; // extent along the value axis
        const across = H ? r.h : r.w;
        // The upright test has NO slack, and the two points it used to allow are
        // the whole defect. The label is centred on the bar in a box `r.w + 8`
        // wide, so `textWidth <= across + 2` lets its ink stand a point proud of
        // the mark on each side — and in a CLUSTER the next bar's label is doing
        // the same thing from the other direction. At 160x120 the bars in a
        // cluster are a point or two apart and the two labels meet.
        //
        // Same shape as the mekko's `width + 8` against a 2pt column gap: a box
        // wider than the mark it labels bleeds into the neighbour, and the room
        // a label has is the mark itself. A label that no longer fits is dropped
        // rather than drawn over its neighbour — one unreadable pair is worse
        // than one missing number, which is the answer every other fit here
        // gives.
        const fits = H
          ? along >= textWidth(label, fs) + 2 && across >= fs * LABEL_FIT
          : along >= fs * LABEL_FIT && textWidth(label, fs) <= across;
        if (fits) {
          nodes.push({
            kind: "text",
            x: r.x - 4,
            y: r.y + r.h / 2 - fs * 0.75,
            w: r.w + 8,
            h: fs * 1.5,
            text: label,
            fontSize: fs,
            // Against the painted fill, not the original series colour: a hollow
            // PL/BU bar shows the canvas, and a PY/FC tint is far lighter than `fill`.
            color: contrastInk(seg.fill === "none" ? style.background : seg.fill),
            align: "center",
            valign: "middle",
            name: `label-${si}-${c}`,
          });
        }
      }
    });
    seriesLevels.push(levels);

    const topV = pct
      ? denominators[c] > 0
        ? posTotals[c] / denominators[c]
        : 0
      : stacked
        ? Math.max(...ups)
        : clusteredTopValue(data.series.map((s) => s.values[c] ?? 0));
    const topQ = qOf(Math.max(0, topV));
    columnTop.push(H ? frame.x + topQ : frame.y + frame.h - topQ);
    drawnTopValue.push(topV);

    // Clustered-stacked: one total per stack sub-column (vertical only).
    if (decor.totals && !pct && nStacks > 1 && !H) {
      stackIds.forEach((id, sp) => {
        /**
         * THE SAME GATE THE BRANCH BELOW HAS, AND THIS ONE WENT WITHOUT IT.
         *
         * The `else if` below reads `columnHasData(data.series, c)`, and its
         * comment says it "gates BOTH branches below ... so a third one cannot
         * be added past it". This branch is not below it — it is ABOVE it, and
         * was written afterwards, so it slipped past the guard that comment
         * promised.
         *
         * Measured 2026-09-28, four series in two stacks with Q2 blank in all
         * of them: `total-1-s0 = "0"` and `total-1-s1 = "0"`, while the
         * single-stack control over the same blank column correctly printed no
         * `total-1` at all. It is the defect `totals.ts` already records — a sum
         * of nothing is 0, which is right for the stack's reach and wrong for a
         * label, because it tells the reader the business measured zero where
         * the truth is that nobody filled the cells in.
         *
         * Gated PER SUB-STACK, because that is the column this label sits over:
         * one stack can be blank while its neighbour is not, and only the blank
         * one should go unlabelled.
         */
        if (
          !columnHasData(
            data.series.filter((s) => (s.stack ?? 0) === id),
            c,
          )
        )
          return;
        const subX = centers[c] - colThick / 2 + sp * stackThick;
        const subTopQ = qOf(Math.max(0, ups[sp]));
        const total = data.series.reduce((a, s) => a + ((s.stack ?? 0) === id ? (s.values[c] ?? 0) : 0), 0);
        // Same band as the per-category total below, for the same reason: this
        // one sits over a sub-column, which reaches the top of the plot just as
        // readily.
        const subFs = aboveMarkFontSize(fs * 0.95, frame.y + frame.h - subTopQ, titleInkBottom(cfg, style), 1.53);
        // As a RATIO of the unshrunk size, so the box and the font move together
        // and a label that needed no shrinking is byte-identical. Written as
        // `subFs * 1.53` first, and 0.95 * 1.53 is 1.4535 against the 1.45 that
        // was there — four labels on a showcase slide moved three hundredths of
        // a point, which is the radar's tick lesson repeated one file over.
        const subScale = subFs / (fs * 0.95);
        if (subFs > 0)
          nodes.push({
            kind: "text",
            x: subX - 4,
            y: frame.y + frame.h - subTopQ - fs * 1.45 * subScale,
            w: stackThick + 8,
            h: fs * 1.4 * subScale,
            text: formatNumber(total, fmt),
            fontSize: subFs,
            bold: true,
            color: style.text,
            align: "center",
            valign: "bottom",
            name: `total-${c}-s${sp}`,
          });
      });
    } else if (decor.totals && !pct && columnHasData(data.series, c)) {
      // `columnHasData` gates BOTH branches below, because both print the same
      // number and a category with nothing in it has no total to print. It sums
      // to 0 — "missing cells count as 0", which is right for the stack's reach
      // and wrong for a label — and `total-3 = "0"` told the reader the business
      // measured zero where the truth was an empty column. Gated here rather
      // than inside each branch so a third one cannot be added past it.
      if (H) {
        // Listed above (`sidewaysTotals`), because the frame made room for them.
        for (const st of sideTotals[c] ?? []) {
          const node = sideTotalNode(st, frame, qOf, cfg.width, style);
          if (node) nodes.push(node);
        }
      } else {
        // Upright, a total is centred on its column SLOT and was drawn at the
        // chart font however narrow that slot is — so on a small frame a
        // three-digit total ran into its neighbour's. `"113"` is 17.4pt at the
        // default font in a 13pt slot at 80x60, and the totals are the one
        // family here that never scaled while the title, the category names and
        // the series labels all did.
        //
        // Fit to the slot, then drop past the floor: the same two-step the
        // clustered in-bar labels take, and the horizontal branch above already
        // takes against its row pitch. Last resort — a total that already fits
        // keeps `fs` exactly, so no ordinary chart moves.
        const text = formatNumber(signedTotals[c], fmt);
        // Two bounds, in order: the SLOT sideways, and the band between the
        // title and the column's own top upright. The second used to be a clamp
        // to y=0, which is where the TITLE is — so a total that could not fit
        // over its column was drawn across the chart's own title instead of off
        // the top of it. Both defects, and the clamp traded one for the other.
        let tf = aboveMarkFontSize(fs, frame.y + frame.h - topQ, titleInkBottom(cfg, style), 1.45);
        while (tf > MIN_LABEL_FS && textWidth(text, tf, true) > slotLen) tf -= 0.5;
        // The box and the font move TOGETHER: `tf === fs` reproduces the old
        // geometry byte for byte, and a smaller label needs less clearance over
        // the bar it names.
        if (tf >= MIN_LABEL_FS && textWidth(text, tf, true) <= slotLen)
          nodes.push({
            kind: "text",
            x: centers[c] - slotLen / 2,
            // `aboveMarkFontSize` has already guaranteed this lands under the
            // title and inside the chart, so there is no clamp here any more.
            // The total sits `tf * 1.45` over its column's top, and where that
            // band cannot carry a readable number the total is not drawn — an
            // overlapping label does not "still read" when what it overlaps is
            // the title.
            y: frame.y + frame.h - topQ - tf * 1.45,
            w: slotLen,
            h: tf * 1.4,
            text,
            fontSize: tf,
            bold: true,
            color: style.text,
            align: "center",
            valign: "bottom",
            name: `total-${c}`,
          });
      }
    }
  }

  // Grand total (think-cell 14): one label at the top-right showing the sum of
  // every category total. A FIXED anchor in the de-collision pass, so a tall
  // right-hand column's own (movable) total nudges around it. Vertical only, and
  // never on a 100% chart, where every column totals the same 100%.
  // Drawn only where the band above the plot is ON the canvas. `frame.y` is the
  // title plus the totals row, and this sits `fs * 1.5` above it with no floor —
  // so at a 32pt font on a short frame the whole label was drawn above y=0,
  // 35.8pt past the top of an 80x60 chart. Clamping it down instead would put it
  // in the title, which is the move this engine already measured and reverted
  // for the CAGR caption: a fixed anchor that lands on other text is worse than
  // one that is not drawn. It is a summary of numbers the chart already shows.
  const grandY = frame.y - fs * 1.5;
  if (decor.grandTotal && !pct && !H && n > 0 && grandY >= 0)
    nodes.push(grandTotalNode(signedTotals, frame, grandY, fs, fmt, style));

  // IBCS variance tier: a strip below the columns showing an actual series'
  // deviation from a reference (plan / previous year) as signed bars from a zero
  // line. Vertical only; the band height was reserved in computeFrame.
  if (decor.variance && !H && vframe && vframe.res.varianceH > 0) {
    const { actual, reference, mode = "absolute", goodIsUp = true } = decor.variance;
    const av = data.series[actual]?.values ?? [];
    const rv = data.series[reference]?.values ?? [];
    const deltas = data.categories.map((_, c) => {
      const a = av[c];
      const r = rv[c];
      if (a == null || r == null) return null;
      return mode === "percent" ? (r !== 0 ? ((a - r) / Math.abs(r)) * 100 : null) : a - r;
    });
    const maxAbs = maxOf(
      deltas.filter((d): d is number => d != null).map((d) => Math.abs(d)),
      0,
    );
    const bandTop = frame.y + frame.h;
    const bandH = vframe.res.varianceH;
    const zeroY = bandTop + bandH * 0.5;
    const halfH = bandH * 0.24; // leaves room for the delta label at the bar tip
    const scale = maxAbs > 0 ? halfH / maxAbs : 0;
    nodes.push({
      kind: "line",
      x1: frame.x,
      y1: zeroY,
      x2: frame.x + frame.w,
      y2: zeroY,
      stroke: style.axis,
      strokeWidth: 1,
      name: "variance-zero",
    });
    const GOOD = "#0ca30c";
    deltas.forEach((d, c) => {
      if (d == null) return;
      const favorable = goodIsUp ? d >= 0 : d <= 0;
      const color = d === 0 ? style.mutedText : favorable ? GOOD : style.negative;
      const barLen = Math.abs(d) * scale;
      const barW = Math.min(colThick, slotLen * 0.5);
      const up = d >= 0;
      const barY = up ? zeroY - barLen : zeroY;
      nodes.push({
        kind: "rect",
        x: centers[c] - barW / 2,
        y: barY,
        w: barW,
        h: barLen,
        fill: color,
        name: `variance-bar-${c}`,
      });
      // The SIGN IS THIS LABEL'S OWN, so the chart's `forceSign` is switched off
      // for the number: `fmt` carries it, `formatNumber` adds a "+" of its own to
      // a positive value, and the two met as "++20" (and "++20€m" with a suffix).
      // A signed delta is exactly where an author turns `forceSign` on. It also
      // keeps the "+0" a zero delta has always printed, which `forceSign` alone
      // would have turned into "0".
      //
      // Percent mode goes through `formatPercent` with the chart's locale and
      // its authored decimals (whole percent by default), as every other percent
      // label in the engine does. It was built by hand as `${Math.round(d)}%`, so a
      // German chart printed "+5%" beside its own CAGR's "+7,8 % p.a." and a
      // small unfavourable delta printed "0%" under a red bar whatever the
      // decimals said. Its sign stays this label's own, as above.
      const text =
        (d >= 0 ? "+" : "") +
        (mode === "percent"
          ? formatPercent(d / 100, authoredDecimals(cfg.numberFormat) ?? 0, false, cfg.numberFormat?.locale)
          : formatNumber(d, { ...fmt, forceSign: false }));
      nodes.push({
        kind: "text",
        x: centers[c] - slotLen / 2,
        y: up ? barY - fs * 1.05 : barY + barLen + 1,
        w: slotLen,
        h: fs * 1.05,
        text,
        fontSize: fs * 0.85,
        bold: true,
        color,
        align: "center",
        valign: up ? "bottom" : "top",
        name: `variance-label-${c}`,
      });
    });
  }

  // `nStacks === 1` and `stacked` are facts about the DATA's shape, so they are
  // read here rather than inside the helper — see `connectorNodes`.
  if (decor.connectors && stacked && nStacks === 1)
    nodes.push(...connectorNodes(posBounds, negBounds, n, { H, frame, centers, colThick, qOf }, style));

  if (!H) nodes.push(...breakMarkerNodes(frame, scale, style, cfg.width));

  // Zero baseline: horizontal line (vertical charts) or vertical line (bars).
  if (H) {
    nodes.push({
      kind: "line",
      x1: y0,
      y1: frame.y,
      x2: y0,
      y2: frame.y + frame.h,
      stroke: style.axis,
      strokeWidth: 1,
      name: "baseline",
    });
  } else {
    nodes.push(baselineNode(frame, y0, style));
  }

  if (decor.seriesLabels && !H) {
    nodes.push(...seriesLabelNodes(cfg, style, frame, lastSegMid as (number | null)[]));
  }

  return {
    nodes,
    anchors: {
      categoryX: centers,
      categoryWidth: data.categories.map(() => colThick),
      columnTop,
      // Stacked keeps the signed total, which IS the drawn column top there.
      // Clustered takes the value `columnTop` was placed at — the tallest bar —
      // because the sum of a clustered category is drawn nowhere on the chart.
      // Two consumers put ink at whatever this says: the Error-row whiskers
      // (`base = a.columnValue[c]`) and `decorations.valueLines: [{mode:"mean"}]`.
      // With the sum, a 3-category 2-series chart anchored its whiskers at
      // y = -3, -80 and -63 on a 300pt canvas, and its mean line at y = -141
      // labelled "Ø 46" against a value axis topping out near 30 — real shapes
      // on the slide ABOVE the chart, since the Office renderer applies no clamp.
      // `decorations.difference`/`cagr` were hit more quietly: their Y came from
      // `columnTop` and their NUMBER from here, so the arrow sat over a +25% rise
      // and read "+29%".
      columnValue: pct ? posTotals : stacked ? signedTotals : drawnTopValue,
      // WHICH OF THOSE ARE MEASUREMENTS. All three arrays above are built with
      // `?? 0`, so a category nobody filled in is a zero here, indistinguishable
      // from a measured one — and the mean value line averaged it in, and
      // counted it in the denominator. See LayoutAnchors. Every layout that
      // builds `columnValue` with `?? 0` has to answer, not only this one: the
      // line family draws `valueLines` too (see `firstSeriesHasData`), and this
      // comment used to say otherwise.
      columnHasData: data.categories.map((_, c) => columnHasData(data.series, c)),
      // What the right-margin names were ANCHORED to, before the spread moved
      // them. The combo re-lays this gutter with its own line names added, and
      // it needs where the columns started, not where they settled.
      seriesLabelAnchors: lastSegMid as (number | null)[],
      seriesLevels,
      baselineY: y0,
      plot: { x: frame.x, y: frame.y, w: frame.w, h: frame.h },
      valueToY: pct || H ? undefined : scale.toY,
      valueToX: H && !pct ? (v: number) => frame.x + qOf(v) : undefined,
    },
  };
}
