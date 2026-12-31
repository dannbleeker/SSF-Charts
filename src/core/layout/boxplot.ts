import type { ChartConfig, ChartStyle, Decorations, NumberFormat } from "../types";
import { textWidth, type SceneNode, type TextNode } from "../scene";
import { formatNumber, isWhole, resolveFormat, tickStepFloor } from "../format";
import { maxOf, minOf, pushAll } from "../agg";
import { seriesColor } from "../style";
import { lerpColor, flatOver } from "../color";
import {
  titleInkBottom,
  aboveMarkFontSize,
  bandFontSize,
  baselineNode,
  chromeNodes,
  computeFrame,
  computeFrameHorizontal,
  legendRowCount,
  sidewaysLegendX,
  titleHeight,
  valueScale,
  type Frame,
  type ValueScale,
} from "./frame";
import { horizontalChrome, legendRow, type LayoutResult } from "./column";
import { checkNodeBudget } from "../node-budget";

/** The five-number-summary datasheet rows. */
const SUMMARY_ROWS: [keyof FiveNum, RegExp][] = [
  ["min", /^min$/i],
  ["q1", /^q1$/i],
  ["median", /^median$/i],
  ["q3", /^q3$/i],
  ["max", /^max$/i],
];
const MEAN_ROW = /^mean$/i;
const OUTLIER_ROW = /^outliers?\b/i;

/**
 * The ink of the mean marker `×` as a multiple of the size it is drawn at: from 0.44 above the mean's position to 0.57
 * below it, and as wide as the glyph.
 */
const MEAN_INK_W = textWidth("×", 1, true);
const MEAN_INK_UP = 0.44;
const MEAN_INK_DOWN = 0.57;

/**
 * The mean marker for the mean at `at`, or null when the plot has no room for one that can be read.
 *
 * The marker sits at the one place a layout cannot move it from, the mean's value, so it gives up size instead (as
 * `markInFrame` does for a line's markers) and is dropped below `MIN_LABEL_FS`: the box and whiskers still say where
 * the data is. Each bound goes through `bandFontSize`, and the box scales by a RATIO that is exactly 1 when the marker
 * fits, so an ordinary chart's geometry does not move by a rounding.
 *   - the PLOT on every side: the glyph's ink stays inside the rectangle the data is drawn in, below the title's ink.
 *   - the NEIGHBOUR along the category axis: `pitch` is the distance to the next mean marker (the slot, or a group's
 *     sub-slot); the glyph needs its width upright and its height sideways.
 */
function meanMark(
  cfg: ChartConfig,
  style: ChartStyle,
  frame: { x: number; y: number; w: number; h: number },
  at: { x: number; y: number },
  pitch: number,
  sideways: boolean,
  name: string,
): TextNode | null {
  const fs = style.fontSize;
  const top = Math.max(frame.y, titleInkBottom(cfg, style));
  const fits = [
    bandFontSize(fs, 2 * Math.min(at.x - frame.x, frame.x + frame.w - at.x), MEAN_INK_W),
    bandFontSize(fs, at.y - top, MEAN_INK_UP),
    bandFontSize(fs, frame.y + frame.h - at.y, MEAN_INK_DOWN),
    bandFontSize(fs, pitch, sideways ? MEAN_INK_UP + MEAN_INK_DOWN : MEAN_INK_W),
  ];
  if (!fits.every((f) => f > 0)) return null;
  const size = minOf(fits);
  const k = size / fs;
  return {
    kind: "text",
    x: at.x - fs * 0.6 * k,
    y: at.y - fs * 0.7 * k,
    w: fs * 1.2 * k,
    h: fs * 1.4 * k,
    text: "×",
    fontSize: size,
    bold: true,
    color: style.neutral,
    align: "center",
    valign: "middle",
    name,
  };
}

interface FiveNum {
  min: number;
  q1: number;
  median: number;
  q3: number;
  max: number;
}

interface Box extends FiveNum {
  mean?: number;
  outliers: number[];
  /** Raw observations (raw-sample mode only), for the optional jitter overlay. */
  samples?: number[];
}

/** Excel-style exclusive/inclusive quartile on a sorted sample. */
function quartile(sorted: number[], p: number, method: "exclusive" | "inclusive"): number {
  const n = sorted.length;
  const rank = method === "exclusive" ? p * (n + 1) - 1 : p * (n - 1);
  const lo = Math.max(0, Math.min(n - 1, Math.floor(rank)));
  const hi = Math.max(0, Math.min(n - 1, Math.ceil(rank)));
  return sorted[lo] + (sorted[hi] - sorted[lo]) * (rank - lo);
}

/** A boxplot's datasheet rows indexed by group once, with memoised per-group lookups. */
function indexBoxplotRows(allSeries: ChartConfig["data"]["series"]) {
  // Grouped boxplots: "Min | 2024"-style suffixes split rows into groups.
  const baseName = (name: string) => name.split("|")[0].trim();
  const groupOf = (name: string) => (name.includes("|") ? name.split("|").slice(1).join("|").trim() : "");
  // The rows are indexed ONCE, each row's group and base name parsed a single time, so the lookups below do not scan
  // every row per group and category.
  type Series = (typeof allSeries)[number];
  type Row = { srs: Series; base: string };
  const groupNames: string[] = [];
  const rowIndex = new Map<string, Row[]>();
  for (const srs of allSeries) {
    const g = groupOf(srs.name);
    let rows = rowIndex.get(g);
    if (!rows) {
      rows = [];
      rowIndex.set(g, rows);
      groupNames.push(g);
    }
    rows.push({ srs, base: baseName(srs.name) });
  }
  const rowsOf = (g: string) => (rowIndex.get(g) ?? []).map((r) => r.srs);
  // Memoised per group (and per name pattern): a category must not redo the group's scan.
  const rowsMemo = new Map<string, Series[]>();
  const groupRows = (g: string) => {
    let rows = rowsMemo.get(g);
    if (!rows) rowsMemo.set(g, (rows = rowsOf(g)));
    return rows;
  };
  const findMemo = new Map<RegExp, Map<string, Series | undefined>>();
  const find = (g: string, re: RegExp) => {
    let byGroup = findMemo.get(re);
    if (!byGroup) findMemo.set(re, (byGroup = new Map()));
    if (!byGroup.has(g)) byGroup.set(g, (rowIndex.get(g) ?? []).find((r) => re.test(r.base))?.srs);
    return byGroup.get(g);
  };
  const outlierRowsMemo = new Map<string, Series[]>();
  const outlierRows = (g: string) => {
    let rows = outlierRowsMemo.get(g);
    if (!rows)
      outlierRowsMemo.set(
        g,
        (rows = (rowIndex.get(g) ?? []).filter((r) => OUTLIER_ROW.test(r.base)).map((r) => r.srs)),
      );
    return rows;
  };
  return { groupNames, groupRows, find, outlierRows };
}

/** Every group is raw samples (none carries all five summary rows): each datasheet row is one observation. */
export function boxplotRowsAreObservations(series: ChartConfig["data"]["series"]): boolean {
  const { groupNames, find } = indexBoxplotRows(series);
  return groupNames.length > 0 && groupNames.every((g) => !SUMMARY_ROWS.every(([, re]) => find(g, re)));
}

/**
 * Every box the chart draws, in group-major order, plus the flat list of values they span. The layout scales to these
 * and `boxplotExtent` reports them, so the two cannot drift apart: the mean±SD whiskers reach beyond the raw samples.
 */
export function boxplotBoxes(cfg: ChartConfig): {
  groupNames: string[];
  grouped: (Box | null)[][];
  all: number[];
  drawn: number[];
  /** Per group, the first colour any of its rows names (`series.color`), else undefined: the palette's. */
  groupColors: (string | undefined)[];
} {
  const { data } = cfg;
  const opts = cfg.boxplot ?? {};
  const { groupNames, groupRows, find, outlierRows } = indexBoxplotRows(data.series);
  // A group is a five-number SUMMARY only when it carries all five rows: in raw-sample mode a row is named after
  // whatever the observation is called (Anna, Ben, Max, or Q1..Q4), and one stray match must not switch the chart to
  // summary mode. A half-typed summary (Median misspelt) is read as observations. Decided PER GROUP, because the rows of
  // "| 2024" and "| 2025" are separate sheets that share a chart.
  const summaryGroups = new Set(groupNames.filter((g) => SUMMARY_ROWS.every(([, re]) => find(g, re))));

  const boxFor = (g: string, c: number): Box | null => {
    if (summaryGroups.has(g)) {
      const summary = {} as FiveNum;
      for (const [key, re] of SUMMARY_ROWS) {
        const v = find(g, re)?.values[c];
        if (v == null) return null;
        summary[key] = v;
      }
      const mean = find(g, MEAN_ROW)?.values[c] ?? undefined;
      const outliers = outlierRows(g)
        .map((srs) => srs.values[c])
        .filter((v): v is number => v != null);
      return { ...summary, mean: mean ?? undefined, outliers };
    }
    // Raw samples: this category's column across the group's rows.
    const sample = groupRows(g)
      .map((srs) => srs.values[c])
      .filter((v): v is number => v != null)
      .sort((a, b) => a - b);
    if (!sample.length) return null;
    // One reading is a box of no height at its value, so a sheet of one row still shows its numbers.
    if (sample.length === 1) {
      const v = sample[0];
      return { min: v, q1: v, median: v, q3: v, max: v, mean: undefined, outliers: [], samples: sample };
    }
    // Mean±SD variant: box = mean ± 1·SD, centre = mean, whiskers = mean ± 2·SD.
    if (opts.meanSd) {
      const mean = sample.reduce((a, b) => a + b, 0) / sample.length;
      const variance = sample.reduce((a, b) => a + (b - mean) ** 2, 0) / (sample.length - 1);
      const sd = Math.sqrt(variance);
      return {
        min: mean - 2 * sd,
        q1: mean - sd,
        median: mean,
        q3: mean + sd,
        max: mean + 2 * sd,
        mean: undefined,
        outliers: [],
        samples: sample,
      };
    }
    const method = opts.quartileMethod ?? "exclusive";
    const q1 = quartile(sample, 0.25, method);
    const q3 = quartile(sample, 0.75, method);
    const median = quartile(sample, 0.5, "inclusive");
    const whiskers = opts.whiskers ?? "tukey";
    let lo = sample[0];
    let hi = sample[sample.length - 1];
    let outliers: number[] = [];
    if (whiskers === "tukey") {
      // A length: a negative one has no fence to give, and is read as the default.
      const k = (opts.iqrMultiplier ?? -1) >= 0 ? opts.iqrMultiplier! : 1.5;
      const loFence = q1 - k * (q3 - q1);
      const hiFence = q3 + k * (q3 - q1);
      const inside = sample.filter((v) => v >= loFence && v <= hiFence);
      lo = inside[0] ?? q1;
      hi = inside[inside.length - 1] ?? q3;
      outliers = sample.filter((v) => v < loFence || v > hiFence);
    }
    const mean = opts.showMean ? sample.reduce((a, b) => a + b, 0) / sample.length : undefined;
    return { min: lo, q1, median, q3, max: hi, mean, outliers, samples: sample };
  };

  // boxes[g][c]
  const grouped = groupNames.map((g) => data.categories.map((_, c) => boxFor(g, c)));
  const all = grouped
    .flat()
    // The quartiles and the median too: a summary typed out of order still draws each where its number says.
    .flatMap((b) =>
      b ? [b.min, b.q1, b.median, b.q3, b.max, ...b.outliers, ...(b.mean != null ? [b.mean] : [])] : [],
    );
  // The jitter overlay plots every raw observation. The box normally spans them, but the mean±SD whiskers stop at
  // mean ± 2·SD and report no outliers, so the scale needs the dots; the number format does not.
  const drawn = opts.jitter ? [...all, ...grouped.flat().flatMap((b) => b?.samples ?? [])] : all;
  const groupColors = groupNames.map((g) => groupRows(g).find((s) => s.color)?.color);
  return { groupNames, grouped, all, drawn, groupColors };
}

/**
 * The one value scale every box is drawn against, as a function of the frame, because `computeFrame` sizes the
 * value-axis column from the ticks the scale prints. The domain follows the data (no forced zero), as violin and
 * candlestick do; `cfg.scale` overrides.
 *
 * `computeFrame` asks it BEFORE a grouped chart's legend takes its rows off the top, so it measures a plot as tall as
 * the final one or taller. The ticks are the same, so the column errs wide and is never narrower than the axis prints.
 */
function boxplotScaleOf(cfg: ChartConfig, drawn: readonly number[]): (frame: Frame) => ValueScale {
  const lo = drawn.length ? minOf(drawn) : 0;
  const hi = drawn.length ? maxOf(drawn) : 1;
  return (f) => valueScale(f, lo, hi, cfg.scale, undefined, undefined, false, tickStepFloor(cfg.numberFormat));
}

/** The plane the boxes are drawn on: which way the value axis runs, the plot rectangle, and the value → coordinate map. */
interface BoxPlane {
  /** Sideways: the value axis runs along x and the categories down y. */
  H: boolean;
  frame: Frame;
  /** Value coordinate along the value axis (x when horizontal, y otherwise). */
  qOf: (v: number) => number;
}

/** Category-axis point p + value-axis point q → chart coordinates. */
const planePoint = (H: boolean, p: number, q: number) => (H ? { x: q, y: p } : { x: p, y: q });

function segLine(
  H: boolean,
  p1: number,
  q1: number,
  p2: number,
  q2: number,
  weight: number,
  stroke: string,
  name: string,
): SceneNode {
  const a = planePoint(H, p1, q1);
  const b = planePoint(H, p2, q2);
  return { kind: "line", x1: a.x, y1: a.y, x2: b.x, y2: b.y, stroke, strokeWidth: weight, name };
}

/** Where one box sits: its category, its position along the category axis, its width and colour. */
interface BoxSlot {
  c: number;
  /** Centre along the category axis. */
  p: number;
  /** Box width, and the width of the next marker along the category axis. */
  w: number;
  pitch: number;
  fill: string;
  /** "-g<i>" in a grouped chart, "" otherwise: keeps node names unique per group. */
  suffix: string;
}

/**
 * The frame (and the value scale it carries) the boxes are drawn in. A grouped boxplot draws a wrapping group legend
 * at the top; the frame budgets only one row of headroom, so one extra row per wrapped row is reserved and the plot
 * pushed down.
 */
function boxplotPlane(
  cfg: ChartConfig,
  style: ChartStyle,
  decor: Decorations,
  groupNames: string[],
  drawn: readonly number[],
): BoxPlane & { scale: ValueScale } {
  const fs = style.fontSize;
  const H = !!cfg.horizontal;
  // One shared value scale across every box.
  const scaleOf = boxplotScaleOf(cfg, drawn);
  let frame = H
    ? computeFrameHorizontal(cfg, style, { ...decor, seriesLabels: false, totals: false })
    : computeFrame(cfg, style, { ...decor, seriesLabels: false }, [], scaleOf).frame;
  if (groupNames.length > 1 && decor.seriesLabels) {
    const rows = legendRowCount(groupNames.filter(Boolean), fs, sidewaysLegendX(cfg, style, frame.x), cfg.width - 4);
    // The legend ends over the topmost gridline and its number, except on a chart too low to give it a row.
    const clear = titleHeight(cfg, style) + rows * fs * 1.6 + (H ? 0 : fs * 0.5) - frame.y;
    const band = Math.max((rows - 1) * fs * 1.6, frame.h - clear > fs * 6 ? clear : 0);
    if (band > 0) frame = { ...frame, y: frame.y + band, h: frame.h - band };
  }
  const scale = scaleOf(frame);
  // Value coordinate along the value axis (x when horizontal, y otherwise), clamped like `scale.toY`.
  const qOf = H
    ? (v: number) =>
        frame.x + Math.max(0, Math.min(frame.w, ((v - scale.min) / (scale.max - scale.min || 1)) * frame.w))
    : scale.toY;
  return { H, frame, qOf, scale };
}

/** The whiskers, with caps. */
function whiskerNodes(b: Box, slot: BoxSlot, plane: BoxPlane, style: ChartStyle): SceneNode[] {
  const { H, qOf } = plane;
  const { c, p, suffix } = slot;
  const capW = slot.w * 0.45;
  return [
    segLine(H, p, qOf(b.max), p, qOf(b.q3), 0.75, style.axis, `whisker-hi-${c}${suffix}`),
    segLine(H, p, qOf(b.q1), p, qOf(b.min), 0.75, style.axis, `whisker-lo-${c}${suffix}`),
    segLine(H, p - capW / 2, qOf(b.max), p + capW / 2, qOf(b.max), 0.75, style.axis, `cap-hi-${c}${suffix}`),
    segLine(H, p - capW / 2, qOf(b.min), p + capW / 2, qOf(b.min), 0.75, style.axis, `cap-lo-${c}${suffix}`),
  ];
}

/**
 * The Q1–Q3 box (notched at the median CI when raw samples give us n), and the
 * half-width the median line is drawn at: the notch's waist when notched, the
 * box's width otherwise.
 */
function boxBodyNodes(
  b: Box,
  slot: BoxSlot,
  plane: BoxPlane,
  opts: NonNullable<ChartConfig["boxplot"]>,
  style: ChartStyle,
): { nodes: SceneNode[]; medHalf: number } {
  const { H, qOf } = plane;
  const { c, p, suffix, fill } = slot;
  const gBoxW = slot.w;
  const boxFill = lerpColor(style.background, flatOver(fill, style.background), 0.22);
  const qQ1 = qOf(b.q1);
  const qQ3 = qOf(b.q3);
  const qMed = qOf(b.median);
  const notch = !!opts.notch && !opts.meanSd && !!b.samples && b.samples.length >= 3;
  if (notch) {
    const ci = (1.57 * (b.q3 - b.q1)) / Math.sqrt(b.samples!.length);
    const qMedHi = qOf(Math.min(b.q3, b.median + ci));
    const qMedLo = qOf(Math.max(b.q1, b.median - ci));
    const nx = gBoxW * 0.25;
    const pt = (pp: number, q: number) => planePoint(H, pp, q);
    return {
      medHalf: nx,
      nodes: [
        {
          kind: "polygon",
          points: [
            pt(p - gBoxW / 2, qQ3),
            pt(p + gBoxW / 2, qQ3),
            pt(p + gBoxW / 2, qMedHi),
            pt(p + nx, qMed),
            pt(p + gBoxW / 2, qMedLo),
            pt(p + gBoxW / 2, qQ1),
            pt(p - gBoxW / 2, qQ1),
            pt(p - gBoxW / 2, qMedLo),
            pt(p - nx, qMed),
            pt(p - gBoxW / 2, qMedHi),
          ],
          fill: boxFill,
          stroke: fill,
          strokeWidth: 1,
          name: `box-${c}${suffix}`,
        },
      ],
    };
  }
  const boxLo = Math.min(qQ1, qQ3);
  return {
    medHalf: gBoxW / 2,
    nodes: [
      H
        ? {
            kind: "rect",
            x: boxLo,
            y: p - gBoxW / 2,
            w: Math.abs(qQ1 - qQ3),
            h: gBoxW,
            fill: boxFill,
            stroke: fill,
            strokeWidth: 1,
            name: `box-${c}${suffix}`,
          }
        : {
            kind: "rect",
            x: p - gBoxW / 2,
            y: boxLo,
            w: gBoxW,
            h: Math.abs(qQ1 - qQ3),
            fill: boxFill,
            stroke: fill,
            strokeWidth: 1,
            name: `box-${c}${suffix}`,
          },
    ],
  };
}

/**
 * The observations drawn over the box: with jitter, every raw observation as a
 * deterministically offset dot (golden-ratio spacing keeps it byte-deterministic,
 * no RNG); otherwise just the outlier dots.
 */
function observationNodes(
  b: Box,
  slot: BoxSlot,
  plane: BoxPlane,
  opts: NonNullable<ChartConfig["boxplot"]>,
  style: ChartStyle,
): SceneNode[] {
  const { H, qOf } = plane;
  const { c, p, suffix, fill } = slot;
  if (opts.jitter && b.samples) {
    const jw = slot.w * 0.8;
    return b.samples.map((v, j): SceneNode => {
      const off = ((((j + 1) * 0.6180339887) % 1) - 0.5) * jw;
      const d = planePoint(H, p + off, qOf(v));
      return {
        kind: "ellipse",
        cx: d.x,
        cy: d.y,
        rx: 1.5,
        ry: 1.5,
        fill,
        stroke: style.background,
        strokeWidth: 0.5,
        name: `dot-${c}${suffix}-${j}`,
      };
    });
  }
  // Separate outlier dots — skipped when jitter already draws every point.
  return b.outliers.map((v, i): SceneNode => {
    const o = planePoint(H, p, qOf(v));
    return { kind: "ellipse", cx: o.x, cy: o.y, rx: 2.2, ry: 2.2, fill, name: `outlier-${c}-${i}${suffix}` };
  });
}

/**
 * The median's number, or null when it cannot be placed legibly. Upright it sits ABOVE the median line, so it is
 * fitted to the band the median leaves under the title and the mean marker, and dropped when that band cannot carry a
 * readable number.
 */
function medianLabelNode(
  cfg: ChartConfig,
  style: ChartStyle,
  b: Box,
  slot: BoxSlot,
  plane: BoxPlane,
  fmt: NumberFormat,
  meanFs: number,
): SceneNode | null {
  const fs = style.fontSize;
  const { H, qOf } = plane;
  const { c, p } = slot;
  const gBoxW = slot.w;
  const qMed = qOf(b.median);
  const label = formatNumber(b.median, fmt);
  /**
   * The mean marker is in that band too, when the mean sits above the median. Measured by its INK bottom
   * (`y + fs * 0.57` of the `valign: middle` glyph), not its box, which would drop labels that clear the mark. Below
   * the median the marker is inside the box and nowhere near this label.
   */
  // A marker that was not drawn (see `meanMark`) is nothing to clear.
  const meanY = b.mean != null && meanFs > 0 ? qOf(b.mean) : null;
  const meanInkBottom = meanY != null && meanY < qMed ? meanY + meanFs * MEAN_INK_DOWN : -Infinity;
  const medBandTop = Math.max(titleInkBottom(cfg, style), meanInkBottom);
  // No room between the mean's mark and the median line: full size, for the place under the line.
  const medFs = H
    ? fs * 0.9
    : aboveMarkFontSize(fs * 0.9, qMed, medBandTop, 1.3) ||
      aboveMarkFontSize(fs * 0.9, qMed, titleInkBottom(cfg, style), 1.3);
  const medScale = medFs / (fs * 0.9);
  /**
   * The fit is tested on the PLACED label, not on the band: shrinking to the band cannot clear a mean within a
   * line-height of the median. Where neither place near the line nor the one under it clears the mark, the median
   * NUMBER goes; the median line is still drawn and the `×` says where the mean is.
   */
  const usual = qMed - fs * 1.5 * medScale;
  const boxInk = fs * 1.3 * medScale - medFs * 0.25;
  const clearsMean = (boxY: number) => {
    if (H || meanY == null || medFs <= 0) return true;
    const base = boxY + boxInk;
    return base + medFs * 0.21 <= meanY - meanFs * 0.8 || base - medFs * 0.8 >= meanY + meanFs * MEAN_INK_DOWN;
  };
  // In a low box the usual place strikes the number through with the box's top edge: closer to the median then, or under
  // it, or under a mean mark that stands there. Where neither half of the box has the height, the usual place stays.
  const medY =
    [
      usual,
      qOf(b.q3) + 1 + medFs * 0.72 - boxInk,
      qMed + 1.2 + medFs * 0.72 - boxInk,
      (meanY ?? qMed) + meanFs * MEAN_INK_DOWN + 1 + medFs * 0.8 - boxInk,
    ].find((boxY, i) => {
      const [top, foot] = i < 2 ? [qOf(b.q3) + 0.9, qMed - 1] : [qMed + 1.1, qOf(b.q1) - 0.6];
      const base = boxY + boxInk;
      // Over the mean's mark, at the top of the box, it would read as the mean's number.
      if (i === 1 && meanY != null && meanY < qMed) return false;
      return base - medFs * 0.72 >= top && base <= foot && clearsMean(boxY);
    }) ?? usual;
  if (!(medFs > 0 && clearsMean(medY) && gBoxW >= fs * 1.2 && (H || gBoxW >= textWidth(label, medFs) + 4))) return null;
  return H
    ? {
        kind: "text",
        x: qMed - 30,
        y: p - gBoxW / 2 - fs * 1.35,
        w: 60,
        h: fs * 1.3,
        text: label,
        fontSize: medFs,
        color: style.text,
        align: "center",
        valign: "bottom",
        name: `median-label-${c}`,
      }
    : {
        kind: "text",
        x: p - gBoxW / 2,
        // As a RATIO of the unshrunk size, exactly 1 where nothing shrank, so the box and font move together.
        y: medY,
        w: gBoxW,
        h: fs * 1.3 * medScale,
        text: label,
        fontSize: medFs,
        color: style.text,
        align: "center",
        valign: "bottom",
        name: `median-label-${c}`,
      };
}

/** One box with everything drawn on it: whiskers, body, median line, mean mark, observations and median number. */
function boxNodes(
  cfg: ChartConfig,
  style: ChartStyle,
  decor: Decorations,
  b: Box,
  slot: BoxSlot,
  plane: BoxPlane,
  fmt: NumberFormat,
  labelled: boolean,
): SceneNode[] {
  const opts = cfg.boxplot ?? {};
  const { H, frame, qOf } = plane;
  const { c, p, suffix, fill } = slot;
  const nodes = whiskerNodes(b, slot, plane, style);
  const body = boxBodyNodes(b, slot, plane, opts, style);
  pushAll(nodes, body.nodes);
  const qMed = qOf(b.median);
  nodes.push(segLine(H, p - body.medHalf, qMed, p + body.medHalf, qMed, 1.75, fill, `median-${c}${suffix}`));
  // Settled before the median number below, which has to clear it. The nearest
  // other marker along the category axis is the next slot, or the next group's
  // sub-slot, and a lone box has none.
  const mean =
    b.mean != null
      ? meanMark(cfg, style, frame, planePoint(H, p, qOf(b.mean)), slot.pitch, H, `mean-${c}${suffix}`)
      : null;
  if (mean) nodes.push(mean);
  // Pushed one by one: jitter draws a dot per raw sample, too many to spread.
  for (const n of observationNodes(b, slot, plane, opts, style)) nodes.push(n);
  if (decor.segmentLabels && labelled) {
    const median = medianLabelNode(cfg, style, b, slot, plane, fmt, mean?.fontSize ?? 0);
    if (median) nodes.push(median);
  }
  return nodes;
}

/**
 * Box-and-whisker chart, one box per category. Two datasheet modes:
 *  - Precomputed: rows named Min/Q1/Median/Q3/Max (+ optional Mean,
 *    Outlier …) carry the summary directly — whiskers run to Min/Max. A group
 *    is a summary only when it has all five of those rows.
 *  - Raw samples: every row is an observation; quartiles are computed
 *    (exclusive method) and whiskers use Tukey 1.5×IQR fences with
 *    outliers drawn as dots.
 * Grouped boxplots: suffix rows with "| <group>" ("Min | 2024",
 * "Q1 | 2024", … "Min | 2025", …) — each group gets a side-by-side box
 * per category, colored from the palette, with a legend.
 */
export function layoutBoxplot(cfg: ChartConfig, style: ChartStyle, decor: Decorations): LayoutResult {
  const { data } = cfg;
  const n = data.categories.length;
  const { groupNames, grouped, all, drawn, groupColors } = boxplotBoxes(cfg);
  const nG = groupNames.length;
  // The medians are the numbers printed. That of whole observations need not be whole, and under ten it keeps its fraction as any
  // number worked out from whole ones does, so it does not make the list one with a fraction in it.
  const medians = data.categories.map((_, c) => grouped.flatMap((boxes) => boxes[c]?.median ?? []));
  // Read off the rows as typed: `all` holds means, which are worked out too.
  const typed = data.series.flatMap((s) => s.values.filter((v): v is number => v != null));
  const fmt = resolveFormat(typed.every(isWhole) ? typed : [...all, ...medians.flat()], cfg.numberFormat);
  const plane = boxplotPlane(cfg, style, decor, groupNames, drawn);
  const { H, frame, qOf, scale } = plane;

  const catStart = H ? frame.y : frame.x;
  const catLen = H ? frame.h : frame.w;
  const slotW = catLen / Math.max(1, n);
  // What stands at a category: its box, or its groups' boxes side by side. The decorations keep clear of this.
  const standW = slotW * (nG > 1 ? 0.7 : 0.55);
  const centers = data.categories.map((_, c) => catStart + slotW * (c + 0.5));

  // Summary rows (Min/Q1/…) are anatomy, not series — never a legend.
  const nodes: SceneNode[] = H
    ? horizontalChrome(
        cfg,
        style,
        { ...decor, totals: false, seriesLabels: false },
        frame,
        centers,
        scale,
        (v) => qOf(v) - frame.x,
        // Its baseline is the frame's edge, not zero.
        false,
      )
    : chromeNodes(cfg, style, { ...decor, seriesLabels: false }, frame, centers, scale, false);
  // What a category's groups are to its decorations: the box that reaches highest, as a clustered category's tallest bar.
  const columnTop = data.categories.map(() => (H ? Infinity : frame.y + frame.h));
  const columnTopX = [...centers];

  // Group legend (grouped mode only) — wrapping, via the shared row.
  if (nG > 1 && decor.seriesLabels) {
    pushAll(
      nodes,
      // Past the value axis's title, which stands on the same line, as a sideways chart's legend does.
      legendRow(cfg, style, sidewaysLegendX(cfg, style, frame.x), titleHeight(cfg, style), {
        maxX: cfg.width - 4,
        // Rows with no group's name beside rows with one are a group of their own, with nothing for a legend to say.
        entries: groupNames.flatMap((g, gi) =>
          g ? [{ label: g, color: seriesColor(style, gi, groupColors[gi]), name: `legend-${gi}` }] : [],
        ),
      }),
    );
  }

  const singleFill = seriesColor(style, 0, data.series.find((s) => s.color)?.color);
  // One box per category when ungrouped, so a per-cell colour names that box.
  const cellColors = data.series.find((s) => s.colors)?.colors;
  grouped.forEach((groupBoxes, gi) =>
    groupBoxes.forEach((b, c) => {
      checkNodeBudget(nodes.length, nodes);
      // Sub-slot offset: groups sit side by side within the category slot.
      const subW = standW / nG;
      const p = nG > 1 ? centers[c] - standW / 2 + subW * (gi + 0.5) : centers[c];
      const w = nG > 1 ? Math.max(4, subW - 3) : standW;
      if (!b) return;
      const top = H ? p - w / 2 : Math.min(qOf(b.max), minOf(b.outliers.map(qOf)));
      if (top < columnTop[c]) [columnTop[c], columnTopX[c]] = [top, p];
      const slot: BoxSlot = {
        c,
        p,
        w,
        pitch: nG > 1 ? subW : n > 1 ? slotW : Infinity,
        fill: nG > 1 ? seriesColor(style, gi, groupColors[gi]) : (cellColors?.[c] ?? singleFill),
        suffix: nG > 1 ? `-g${gi}` : "",
      };
      for (const n of boxNodes(cfg, style, decor, b, slot, plane, fmt, nG === 1)) nodes.push(n);
    }),
  );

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
  } else {
    nodes.push(baselineNode(frame, frame.y + frame.h, style));
  }

  return {
    nodes,
    anchors: {
      categoryX: centers,
      categoryWidth: data.categories.map(() => standW),
      columnTop,
      columnTopX,
      // The highest median of the category's groups.
      columnValue: medians.map((m) => (m.length ? maxOf(m) : 0)),
      // No box is no median: a category with a blank summary row, or no raw observation, draws nothing
      // and `columnValue` answers 0 for it, so a mean or an arrow must skip it.
      columnHasData: medians.map((m) => m.length > 0),
      baselineY: H ? frame.x : frame.y + frame.h,
      plot: { x: frame.x, y: frame.y, w: frame.w, h: frame.h },
      valueToY: H ? undefined : qOf,
      // Published for a rotated boxplot too: `bandNodes` reads whichever axis carries the value.
      valueToX: H ? qOf : undefined,
    },
  };
}

/** Value extent for Same Scale, including whisker ends and outliers. */
export function boxplotExtent(cfg: ChartConfig): { min: number; max: number } | null {
  // The boxes, not the raw rows: mean±SD whiskers sit outside the samples, and "Same scale" turns this extent into a
  // hard scale override.
  const { drawn } = boxplotBoxes(cfg);
  return drawn.length ? { min: minOf(drawn), max: maxOf(drawn) } : null;
}
