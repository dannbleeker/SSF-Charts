import type { ChartConfig, ChartStyle, Decorations, NumberFormat } from "../types";
import { contrastInk, ellipsizeName, nameBeside, textWidth, type SceneNode, inkLines, maxLineInk } from "../scene";
import { authoredDecimals, formatNumber, formatPercent, resolveFormat, segmentLabel, shareDecimals } from "../format";
import { seriesColor } from "../style";
import {
  printsOnTitle,
  MIN_LABEL_FS,
  titleInkBottom,
  aboveMarkFontSize,
  bandFontSize,
  chromeNodes,
  computeFrame,
  computeFrameHorizontal,
  endLabelNode,
  fitPlot,
  horizontalLegendFits,
  printedSeriesName,
  roomForEnds,
  sidewaysLegendX,
  titleHeight,
  type EndLabel,
  type Frame,
} from "./frame";
import { legendRow, namesWithoutMark, seriesLabelNodes, type LayoutResult } from "./column";
import { columnHasData, columnPositiveTotal } from "./totals";
import { segmentOrder } from "./segment-order";
import { checkNodeBudget } from "../node-budget";
import { maxOf, pushAll } from "../agg";

/**
 * What a mekko segment prints: the pane's "Label content" menu applied to it, as for a stacked column's segment. The
 * share is the segment's part of ITS column, the proportion the drawn height encodes; the caller has returned for a
 * segment with no value or a column with no total, so `total` is a real divisor. Value alone is the default. An empty
 * `labelContent` list prints nothing, which the caller turns into no text node.
 */
function segmentText(
  cfg: ChartConfig,
  decor: Decorations,
  fmt: NumberFormat,
  value: number,
  total: number,
  series: string,
  category: string,
): string {
  return segmentLabel(decor.labelContent ?? ["value"], {
    value,
    fraction: value / total,
    series,
    category,
    fmt,
    percentDecimals: authoredDecimals(cfg.numberFormat),
  });
}

/**
 * The totals a SIDEWAYS mekko prints past its rows' ends, as the frame wants them: how wide each is at the size its
 * row can carry, and how far along the plot its row ends (all of the way for the %-axis variant, in proportion to its
 * total with units). The size and text are the draw's own, so the strip reserved and the number in it cannot
 * disagree; a row nobody filled in (`measured`) reserves nothing.
 */
function rowEnds(
  totals: number[],
  measured: boolean[],
  extents: number[],
  grand: number,
  catLen: number,
  units: boolean,
  maxTotal: number,
  fmt: NumberFormat,
  fs: number,
): EndLabel[] {
  return totals.flatMap((total, c) => {
    if (!measured[c]) return [];
    const rowFs = bandFontSize(fs, (extents[c] / grand) * catLen, 1.5);
    if (rowFs <= 0) return [];
    return [{ ink: textWidth(formatNumber(total, fmt), rowFs, true), reach: units ? total / maxTotal : 1 }];
  });
}

/** What every column of the mekko is drawn from: the data's totals and the frame they stand in. */
interface MekkoEnv {
  cfg: ChartConfig;
  style: ChartStyle;
  decor: Decorations;
  fmt: NumberFormat;
  /** Sideways: categories are rows. */
  H: boolean;
  frame: Frame;
  totals: number[];
  /** Which columns were MEASURED, as `totals` cannot say — see `layoutMekko`. */
  measured: boolean[];
}

/** One column's place along the category axis and its length along the value axis. */
interface MekkoColumn {
  c: number;
  /** Where the column starts along the category axis. */
  pos: number;
  /** Its extent along the category axis. */
  ext: number;
  /** Its length along the value axis. */
  colLen: number;
}

/** What a mekko draws of the decorations: always its totals, and no value axis, so no room is kept for one either. */
const drawnDecor = (decor: Decorations): Decorations => ({
  ...decor,
  totals: true,
  valueAxis: false,
  gridlines: false,
});

/**
 * The frame the mekko is drawn in, and the x its legend was reserved for. The legend is drawn at the x the
 * RESERVATION was computed for, not at the widened frame: `computeFrameHorizontal` counts legend rows by walking the
 * labels from the legend's own x0, and the widening moves `frame.x` right AFTER that count, so drawing at the new x
 * would wrap onto more rows than were reserved and land them on the bars' labels. The gutter exists for the share
 * suffix on the ROW labels; the legend carries none.
 */
function mekkoFrame(
  cfg: ChartConfig,
  style: ChartStyle,
  decor: Decorations,
  H: boolean,
  shares: readonly string[],
): { frame: Frame; legendX: number } {
  const { data } = cfg;
  const fs = style.fontSize;
  const decorFull = drawnDecor(decor);
  let frame = H
    ? computeFrameHorizontal(cfg, style, decorFull)
    : computeFrame(cfg, style, decorFull, decor.seriesLabels ? data.series.map(printedSeriesName) : []).frame;
  // The x the legend reservation was computed for, captured before the gutter
  // widening below moves `frame.x`.
  const legendX = sidewaysLegendX(cfg, style, frame.x);
  if (H && shares.some(Boolean) && decor.categoryAxis) {
    // Row labels carry a share suffix ("EMEA (32%)") the generic frame reservation does not know about: widen the left
    // gutter. Back through `fitPlot`, because this widening takes a fixed number of points however narrow the chart is
    // and could leave a negative width, which SVG drops and PowerPoint clamps to a sliver.
    // Reserved from the names as they are printed: "(100%)", or a locale's own percent sign, is wider than a stand-in.
    const widest = (names: string[]) => maxOf(names.map((n) => textWidth(n, fs)));
    const extra = Math.max(
      textWidth(" (00%)", fs),
      widest(data.categories.map((c, i) => (shares[i] ? nameBeside(c, shares[i]) : c))) - widest(data.categories),
    );
    frame = fitPlot(cfg, { ...frame, x: frame.x + extra, w: frame.w - extra });
  }
  if (!H) frame = roomForArrows(cfg, style, decor, frame);
  return { frame, legendX };
}

/**
 * Room for the CAGR and difference arrows round a vertical mekko. Every column of a %-axis mekko reaches the plot's
 * top and the last ends at its right edge, so, unlike a stacked column, nothing was set aside for an arrow: the plot
 * gives up a band above for the arrow that clears the totals and its caption, and the width a caption of a
 * hundred-odd percent needs beside the last column.
 */
function roomForArrows(cfg: ChartConfig, style: ChartStyle, decor: Decorations, frame: Frame): Frame {
  const fs = style.fontSize;
  const top = decor.cagr ? fs * 2.4 : 0;
  const margin = cfg.width - (frame.x + frame.w);
  // Ten points past the column, three more to the caption, whose widest ordinary
  // text is "+100%".
  const right = decor.difference ? Math.max(0, 13 + textWidth("+100%", fs, true) + 2 - margin) : 0;
  if (top === 0 && right === 0) return frame;
  return fitPlot(cfg, { ...frame, y: frame.y + top, w: frame.w - right, h: frame.h - top });
}

/**
 * One column's segments, each with its label when it fits. `lastSegMid` is
 * filled in for the last column, which is where the series names are drawn.
 */
function segmentNodes(env: MekkoEnv, col: MekkoColumn, lastSegMid: (number | null)[]): SceneNode[] {
  const { cfg, style, decor, fmt, H, frame, totals } = env;
  const { data } = cfg;
  const n = data.categories.length;
  const fs = style.fontSize;
  const { c, pos, ext, colLen } = col;
  const nodes: SceneNode[] = [];
  let acc = H ? frame.x : frame.y + frame.h;
  segmentOrder(cfg.segmentOrder, data.series, c).forEach((si) => {
    const s = data.series[si];
    const v = Math.max(0, s.values[c] ?? 0);
    if (v === 0 || totals[c] === 0) {
      // No segment in the last column, and still a name — see `namesWithoutMark`.
      // At the running level, which is where the stacked column puts it too.
      if (c === n - 1 && namesWithoutMark(s, seriesColor(style, si, s.color))) lastSegMid[si] = acc;
      return;
    }
    const segLen = (v / totals[c]) * colLen;
    const r = H ? { x: acc, y: pos, w: segLen, h: ext } : { x: pos, y: acc - segLen, w: ext, h: segLen };
    acc = H ? acc + segLen : acc - segLen;
    const fill = seriesColor(style, si, s.colors?.[c] ?? s.color);
    // Transparent "no-fill" segment: it still occupies the column (`acc` has moved past it) but draws nothing,
    // floating the segments above, as in the stacked column. A rect would be painted: the pptx maps a bare word to
    // mid grey and Office.js hands "transparent" to setSolidColor, which rejects it.
    if (fill === "transparent") return;
    // A column with no width is no shape at all, not a hairline of its outline.
    if (ext > 0)
      nodes.push({ kind: "rect", ...r, fill, stroke: style.background, strokeWidth: 0.75, name: `seg-${si}-${c}` });
    if (c === n - 1) lastSegMid[si] = H ? r.x + r.w / 2 : r.y + r.h / 2;
    // The label is centred in r.h and spans r.w in BOTH orientations, so the vertical fit is r.h either way.
    // Horizontal segments also need a length floor: the text box is deliberately 4pt wider than the segment, which
    // lets a row of hairline segments print their labels on top of each other.
    const roomAlong = !H || r.w >= fs * 1.25;
    if (decor.segmentLabels && r.h >= fs * 1.25 && roomAlong) {
      const label = segmentText(cfg, decor, fmt, v, totals[c], printedSeriesName(s), data.categories[c]);
      if (label && textWidth(label, fs) <= r.w + 2 && r.h >= fs * (0.25 + inkLines(label))) {
        nodes.push({
          kind: "text",
          x: r.x - 2,
          y: r.y + r.h / 2 - fs * 0.75,
          w: r.w + 4,
          h: fs * 1.5,
          text: label,
          fontSize: fs,
          color: contrastInk(fill, style.background),
          align: "center",
          valign: "middle",
          name: `label-${si}-${c}`,
        });
      }
    }
  });
  return nodes;
}

/**
 * The column total at the column's end — the Mekko signature — or null where it
 * does not fit or the column was never filled in.
 */
function columnTotalNode(env: MekkoEnv, col: MekkoColumn): SceneNode | null {
  const { cfg, style, fmt, H, frame, totals, measured } = env;
  const fs = style.fontSize;
  const { c, pos, ext, colLen } = col;
  if (H) {
    // Bound by the row it ends, not by the chart's font: a Mekko's rows are proportional to their totals, so a small
    // column gets a thin row. Per row, because rows differ in height; `bandFontSize` is the floor, since a row can be
    // ZERO (all-zero data has no rows) and a font of zero is rejected by OOXML. Also bound by the room beyond the
    // row's end, which the frame reserved (`rowEnds`): the number shrinks to what there is or is left out, never cut.
    // And only for a column somebody filled in: a blank column sums to 0 as a typed 0 does, and the label would
    // assert the second about the first. (An X extent gives a blank column a width, so room is not the gate.)
    return measured[c]
      ? endLabelNode(
          formatNumber(totals[c], fmt),
          frame.x + colLen,
          pos + ext / 2,
          bandFontSize(fs, ext, 1.5),
          cfg.width,
          style,
          `total-${c}`,
        )
      : null;
  }
  // The upright total sits ABOVE the column, and on the %-variant every column fills the plot, so the only room it has
  // is the band the frame reserved over the plot (`fs * 1.5 + 4`), which `fitPlot` spends when the frame cannot pay
  // for its chrome. Fitted to the band that is there and dropped when there is none.
  const colTop = frame.y + frame.h - colLen;
  // Measured from the TITLE's ink, not the top of the chart: clamping to y=0 would put the total on the title, which
  // `aboveMarkFontSize` refuses. And by the column's own WIDTH: narrow columns get narrow slots, so neighbouring labels
  // abut instead of overlapping.
  const totalText = formatNumber(totals[c], fmt);
  let totalFs = aboveMarkFontSize(fs, colTop, titleInkBottom(cfg, style), 1.45);
  while (totalFs > MIN_LABEL_FS && textWidth(totalText, totalFs, true) > ext)
    totalFs = Math.max(MIN_LABEL_FS, totalFs - 0.5);
  // `measured[c]`: the same gate as the sideways branch above, for the same reason.
  if (!(measured[c] && totalFs >= MIN_LABEL_FS && textWidth(totalText, totalFs, true) <= ext)) return null;
  return {
    kind: "text",
    x: pos - 4,
    y: colTop - totalFs * 1.45,
    w: ext + 8,
    h: totalFs * 1.4,
    text: totalText,
    fontSize: totalFs,
    bold: true,
    color: style.text,
    align: "center",
    valign: "bottom",
    name: `total-${c}`,
  };
}

/** The share each category's name carries ("(44%)"), kept apart so that a name cut to its gutter keeps it. */
function shareSuffixes(cfg: ChartConfig, units: boolean, extents: number[], grand: number): string[] {
  return cfg.data.categories.map((_, c) =>
    units
      ? ""
      : `(${formatPercent(extents[c] / grand, shareDecimals(extents[c] / grand), false, cfg.numberFormat?.locale)})`,
  );
}

/**
 * The category names: under each column, or in the left gutter beside each row.
 * The share suffix ("EMEA (32%)") is added for the %-axis variant.
 */
function categoryNameNodes(
  env: MekkoEnv,
  shares: readonly string[],
  centers: number[],
  widths: number[],
  gap: number,
): SceneNode[] {
  const { cfg, style, H, frame } = env;
  const { data } = cfg;
  const n = data.categories.length;
  const fs = style.fontSize;
  const nodes: SceneNode[] = [];
  const catLabels = data.categories.map((cat, c) => (shares[c] ? nameBeside(cat, shares[c]) : cat));
  // A category label sits under its own COLUMN and is as wide as it needs, so one wider than its column would overflow
  // into its neighbour and off the left edge. Shrunk together until the widest fits its column (labels that differ in
  // size read as a hierarchy that is not there), then clipped; `catFs` stays at `fs` whenever they fit.
  let catFs = fs;
  // The room is the column plus the gap it shares with its neighbours, half on each side, so adjacent boxes ABUT
  // rather than overlap.
  const catRoom = (c: number) => widths[c] + gap;
  // Sideways the names stand in a gutter `computeFrameHorizontal` caps at 30% of the width, the same for every row; a
  // name wider than it is CUT to it, not shrunk to, or one long name would take every row's name to 6pt.
  const gutter = Math.max(1, frame.x - 4);
  const overflows = (f: number) => catLabels.some((l, c) => widths[c] > 0 && textWidth(l, f) > catRoom(c));
  while (!H && catFs > 6 && overflows(catFs)) catFs -= 0.5;
  for (let c = 0; c < n; c++) {
    if (H) {
      // Bounded by the gutter (width, shared) AND by the row it names (height, per row): the smaller wins.
      const nameFs = bandFontSize(catFs, catRoom(c), 0.5 + maxLineInk(data.categories));
      if (nameFs > 0)
        nodes.push({
          kind: "text",
          x: 0,
          y: centers[c] - nameFs * 0.75,
          w: gutter,
          h: nameFs * 1.5,
          text: ellipsizeName(data.categories[c], shares[c], nameFs, false, gutter, "name"),
          fontSize: nameFs,
          color: style.text,
          align: "right",
          valign: "middle",
          name: `category-${c}`,
        });
    } else if (!printsOnTitle(cfg, style, frame.y + frame.h + 3)) {
      // Same rule as the shared category axis: a strip squeezed into the
      // title's band is not drawn at all.
      nodes.push({
        kind: "text",
        x: centers[c] - catRoom(c) / 2,
        y: frame.y + frame.h + 3,
        w: catRoom(c),
        h: catFs * 1.4,
        text: ellipsizeName(data.categories[c], shares[c], catFs, false, catRoom(c), "name"),
        fontSize: catFs,
        color: style.text,
        align: "center",
        valign: "top",
        name: `category-${c}`,
      });
    }
  }
  return nodes;
}

/**
 * Mekko (Marimekko) chart. Two variants:
 * - %-axis (default): column widths proportional to column totals, columns
 *   normalized to full height, so segment area ∝ absolute value.
 * - "Mekko with units": explicit column widths from the datasheet's
 *   `X extent` row; column heights represent absolute totals on a value scale.
 * cfg.horizontal rotates the chart: categories become rows.
 */
export function layoutMekko(cfg: ChartConfig, style: ChartStyle, decor: Decorations): LayoutResult {
  const { data } = cfg;
  const n = data.categories.length;
  const fs = style.fontSize;
  const H = !!cfg.horizontal;
  const units = !!data.xExtent?.some((v) => v != null && v > 0);

  const totals = data.categories.map((_, c) => columnPositiveTotal(data.series, c));
  // Which columns were MEASURED, as `totals` cannot say: a column nobody filled in
  // sums to 0 exactly as a typed 0 does. It gates the total printed at the column's
  // end and is published for the mean and the arrows — see `LayoutAnchors`.
  const measured = data.categories.map((_, c) => columnHasData(data.series, c));
  const extents = units ? data.categories.map((_, c) => Math.max(0, data.xExtent?.[c] ?? 0)) : totals;
  const maxTotal = Math.max(1e-9, maxOf(totals));
  // A negative cell is not drawn, nor a column without a width, so they do not round the others either.
  const drawnAt = (c: number) => extents[c] > 0;
  const fmt = resolveFormat(
    [
      ...data.series.flatMap((s) => s.values.filter((v, c): v is number => v != null && v >= 0 && drawnAt(c))),
      ...totals.filter((_, c) => drawnAt(c)),
    ],
    cfg.numberFormat,
  );

  const decorFull = drawnDecor(decor);
  const grand = extents.reduce((a, b) => a + b, 0) || 1;
  const shares = shareSuffixes(cfg, units, extents, grand);
  const { frame: fitted, legendX } = mekkoFrame(cfg, style, decor, H, shares);
  let frame = fitted;
  /**
   * The gutter between columns, and the share of the axis it may take. A flat 2pt would be charged whatever the chart
   * can afford (at 230 categories the gaps alone want the whole axis, `catLen` reaches zero and segments get a
   * negative width), so the gaps are scaled into a budget when they cannot be paid for in full. Below the budget this
   * is exactly 2.
   */
  const GAP_SHARE = 0.5;
  const axisLen = H ? frame.h : frame.w;
  const gap = n > 1 ? Math.min(2, (axisLen * GAP_SHARE) / (n - 1)) : 2;

  const nodes: SceneNode[] = [];
  const centers: number[] = [];
  const widths: number[] = [];
  const columnTop: number[] = [];
  const lastSegMid: (number | null)[] = data.series.map(() => null);

  // Category extent runs along x (vertical) or y (horizontal).
  const catLen = (H ? frame.h : frame.w) - gap * (n - 1);
  // Sideways, the totals stand past the rows' ends in a strip, and a %-axis mekko's rows ALL run to the plot's edge, so
  // the plot gives up the width they ask for. The rows run down y, so the slots above and `catLen` stand whatever the
  // plot's width.
  if (H) frame = roomForEnds(cfg, frame, rowEnds(totals, measured, extents, grand, catLen, units, maxTotal, fmt, fs));
  const env: MekkoEnv = { cfg, style, decor, fmt, H, frame, totals, measured };
  let pos = H ? frame.y : frame.x;

  for (let c = 0; c < n; c++) {
    checkNodeBudget(nodes.length, nodes);
    const ext = (extents[c] / grand) * catLen;
    centers.push(pos + ext / 2);
    widths.push(ext);
    // %-variant: every column fills the plot; units variant: length ∝ total.
    const colLen = units ? (totals[c] / maxTotal) * (H ? frame.w : frame.h) : H ? frame.w : frame.h;
    const col: MekkoColumn = { c, pos, ext, colLen };
    pushAll(nodes, segmentNodes(env, col, lastSegMid));
    columnTop.push(H ? frame.x + colLen : frame.y + frame.h - colLen);
    const total = columnTotalNode(env, col);
    if (total) nodes.push(total);
    pos += ext + gap;
  }

  // Chrome: title only via chromeNodes, custom category labels per orientation.
  pushAll(nodes, chromeNodes(cfg, style, { ...decorFull, categoryAxis: false }, frame, centers));
  if (decor.categoryAxis) pushAll(nodes, categoryNameNodes(env, shares, centers, widths, gap));
  if (H) {
    nodes.push({
      kind: "line",
      x1: frame.x,
      y1: frame.y,
      x2: frame.x,
      y2: frame.y + frame.h,
      stroke: style.axis,
      strokeWidth: 1,
      name: "baseline",
    });
    // Gated by the SAME predicate the reservation uses (`horizontalLegendFits`): drawing a legend into a frame that
    // reserved zero rows for it puts it across the bars, their totals and the row labels.
    if (decor.seriesLabels && data.series.length > 1 && horizontalLegendFits(cfg, style, decorFull)) {
      pushAll(nodes, legendRow(cfg, style, legendX, titleHeight(cfg, style) + 2, { maxX: cfg.width - 4 }));
    }
  } else {
    nodes.push({
      kind: "line",
      x1: frame.x,
      y1: frame.y + frame.h,
      x2: frame.x + frame.w,
      y2: frame.y + frame.h,
      stroke: style.axis,
      strokeWidth: 1,
      name: "baseline",
    });
    if (decor.seriesLabels) pushAll(nodes, seriesLabelNodes(cfg, style, frame, lastSegMid));
  }

  return {
    nodes,
    anchors: {
      categoryX: centers,
      categoryWidth: widths,
      columnTop,
      columnValue: totals,
      // A blank column sums to 0; `measured` keeps an arrow or the mean from reading that as a measurement.
      columnHasData: measured,
      baselineY: H ? frame.x : frame.y + frame.h,
      plot: { x: frame.x, y: frame.y, w: frame.w, h: frame.h },
    },
  };
}
