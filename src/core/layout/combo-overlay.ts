/**
 * The overlay of a combo: line and marker series drawn over the base chart, with their
 * point labels and names. Split out of `column-combo.ts`.
 */
import type { ChartConfig, ChartStyle, Decorations, LayoutAnchors, NumberFormat, Series } from "../types";
import { contrastInk, textWidth, type TextNode } from "../scene";
import { contrastRatio } from "../color";
import { tightBox } from "../collide";
import { clipToWidth } from "../elements";
import { formatNumber, niceTicks, resolveFormat, shareDecimals } from "../format";
import { seriesColor } from "../style";
import { checkNodeBudget } from "../node-budget";
import {
  titleInkBottom,
  aboveMarkFontSize,
  labelBesidePoint,
  pointLabelText,
  bandFontSize,
  markInFrame,
  MIN_LABEL_FS,
  printedSeriesName,
} from "./frame";
import type { LayoutResult } from "./column";
import type { ComboPlan } from "./combo-base";
import { lineNumberFormat } from "./combo-axis";
import { lineMeetsBox, MAX_LABELS, MAX_SEPARATED } from "./line-labels";
import {
  NAME_FLOOR,
  stepAsideOfNames,
  horizontalNameY,
  legendNamesItAndSomethingIsInTheWay,
  ownNamePlacer,
  uprightNameY,
} from "./combo-names";
import type { GutterName } from "./column-names";
import { maxOf, minOf } from "../agg";
import { FillIndex } from "./combo-fill-index";

/**
 * The nearest drawn category before / after `c`, or -1.
 *
 * A line skips its gaps — a null value draws no mark and no label — so "the
 * label beside this one" is not `c - 1`. Measuring against a category that was
 * never drawn would shrink a label to clear something that is not there.
 */
function prevDrawn(drawn: boolean[], c: number): number {
  for (let i = c - 1; i >= 0; i--) if (drawn[i]) return i;
  return -1;
}
function nextDrawn(drawn: boolean[], c: number): number {
  for (let i = c + 1; i < drawn.length; i++) if (drawn[i]) return i;
  return -1;
}

/**
 * Everything the overlay of a combo needs once, so each line and each point label can be
 * drawn from it: the base chart's result and what was settled about the lines' scales,
 * formats and label sizes. One bag, as `ColumnDraw` is, and for the same reason — its
 * consumers are the few functions below, which read nearly all of it between them.
 */
export interface ComboOverlay {
  cfg: ChartConfig;
  style: ChartStyle;
  decor: Decorations;
  plan: ComboPlan;
  /** The base chart, which the overlay draws onto. */
  result: LayoutResult;
  /** Horizontal (bar) base: the value axis runs left-to-right. */
  H: boolean;
  /**
   * The size a line's point labels are drawn at, when horizontal.
   *
   * Sideways the label is centred on its category's ROW, in a box `fs * 1.4`
   * tall, and was bounded by nothing — so once the font outgrew the row pitch
   * the labels of adjacent categories were drawn through each other, which was
   * the largest single group of text collisions left in the engine. Bound by
   * the row, the same way the totals and the category names beside them now
   * are. Upright a point label sits ABOVE its point rather than on a row, so
   * nothing there wants this and `fs` is returned unchanged.
   */
  pointFs: number;
  /** The distance between two category rows (or the plot's height, for one category). */
  rowPitch: number;
  /** Each line's value→coordinate map, hoisted out of the draw loop. */
  toYs: ((v: number) => number)[];
  lineFmts: NumberFormat[];
  /** Does every point carry a label? */
  labelOnAll: boolean;
  /** Per line, per category: the size its label may be, given the other series' on the same row. */
  rowFs: number[][];
  /** The text of line `li`'s label at category `c` — see `comboPointText`. */
  pointText: (li: number, c: number, v: number) => string;
  /** Upright line names, collected for one shared spread down the gutter. */
  gutterExtras: GutterName[];
  /**
   * Where the merge does not run (a secondary axis shares the strip), each line
   * draws its own name — and every name is ALSO kept here, so that if one of them
   * finds nowhere to stand the strip can still be laid out in one pass. See
   * `uprightNameSlot` and the spread in `layoutCombo`.
   */
  spareExtras: GutterName[];
  /** What each homeless name does if the strip cannot be laid out in one pass: shrink into whatever room there is. */
  homeless: (() => void)[];
  names: ReturnType<typeof ownNamePlacer>;
}

/**
 * The text of line `li`'s label at category `c`, which the pane's "Label content"
 * writes like it does for every other point label (`pointLabelText`).
 *
 * The combo's lines printed `formatNumber` whatever it said, so a Pareto asked
 * for ["category"] drew the cumulative percentages beside every point, upright and
 * sideways alike. ONE function, because the two fits below measure this text and
 * the emitter draws it, and a fit that measures a label the chart does not draw
 * is how a number comes to be cut.
 *
 * A list with nothing a point can print (a share is a column's, not a point's, so
 * `["percent"]` is only meant for the columns beside it; `[]` is "no parts") keeps
 * the value the line has always carried: it is the only setting these labels
 * share with the columns, and on independent axes they are how the real values
 * are read at all.
 */
function comboPointText(
  cfg: ChartConfig,
  decor: Decorations,
  lines: Series[],
  lineFmts: NumberFormat[],
): ComboOverlay["pointText"] {
  return (li, c, v) => {
    let fmt = lineFmts[li];
    // A Pareto's line is a running share: 99.6% is not "100%" two columns before the last.
    if (cfg.pareto) fmt = { ...fmt, decimals: shareDecimals(v / 100, fmt.decimals === "auto" ? 0 : fmt.decimals) };
    return pointLabelText(decor, v, printedSeriesName(lines[li]), cfg.data.categories[c], fmt) || formatNumber(v, fmt);
  };
}

/**
 * ONE PRECISION PER SERIES WHEN THE SERIES HAVE THEIR OWN AXES.
 *
 * A single format resolved over every line series at once is right for a
 * shared axis: the points are read against one scale and one tick strip, so
 * they must round the same way. It is wrong for `combo.lineAxes:
 * "independent"`, where each line is zoomed to its own range and NO numeric
 * axis is drawn — the point labels carry the real values since there is no
 * shared numeric axis to read.
 *
 * A union format resolves from the LARGEST series, so the small one lost every
 * digit it had. Measured on `Revenue [1200…1500]` beside `Margin
 * [0.31…0.45]` — exactly the pairing independent axes exist for — the margin
 * line drew perfectly and all four of its labels read "0". The same margin
 * series alone reads 0.31 / 0.34 / 0.38 / 0.45.
 *
 * Per-series only in the independent branch, so a shared-axis combo keeps the
 * one format its tick strip is labelled in and nothing that renders today
 * moves. An explicit `numberFormat.decimals` still wins either way —
 * `resolveFormat` returns it untouched.
 */
function comboLineFormats(cfg: ChartConfig, lines: Series[], independent: boolean): NumberFormat[] {
  const fmt = resolveFormat(
    lines.flatMap((s) => s.values.filter((v): v is number => v != null)),
    lineNumberFormat(cfg),
  );
  return lines.map((s) =>
    independent
      ? resolveFormat(
          s.values.filter((v): v is number => v != null),
          lineNumberFormat(cfg),
        )
      : fmt,
  );
}

/**
 * Each line's value→coordinate map, hoisted out of the draw loop.
 *
 * It was computed inside `lines.forEach`, which was fine while nothing else
 * needed it. The sideways row fit has to know where EVERY series lands
 * at a category before any of them is drawn, and re-deriving the mapping there
 * would be the same arithmetic written twice — two copies that agree until one
 * is edited, which is how a fit comes to measure a label the chart does not
 * draw.
 */
function comboLineScales(
  lines: Series[],
  independent: boolean,
  H: boolean,
  plot: LayoutAnchors["plot"],
  lineToY: (v: number) => number,
): ((v: number) => number)[] {
  return lines.map((s) => {
    // Independent axis: zoom this line to its own value range (a nice-ticked
    // [min,max]) so its shape is visible whatever its units; the point labels
    // carry the real values since there is no shared numeric axis to read.
    const nums = s.values.filter((v): v is number => v != null);
    const ownTicks = independent && nums.length ? niceTicks(minOf(nums), maxOf(nums)) : [0, 1];
    const lo = ownTicks[0];
    const hi = ownTicks[ownTicks.length - 1];
    return independent
      ? H
        ? (v: number) => plot.x + ((v - lo) / (hi - lo || 1)) * plot.w
        : (v: number) => plot.y + plot.h - ((v - lo) / (hi - lo || 1)) * plot.h
      : lineToY;
  });
}

/**
 * Sideways, how big each point label may be given the OTHER SERIES' labels on
 * the same category row, on a chart with more lines or labels than are moved apart. Zero means it is not drawn.
 *
 * `pointFs` bounds these by the row pitch, which is the right bound for one
 * label per row and no bound at all for ten. A horizontal combo with ten line
 * series draws ten numbers along one row, positioned by value, and they ran
 * through each other — the entire remaining `combo-label` residue in the
 * variant sweep, 97 pairs on a single chart shape.
 *
 * Upright this does not arise: there each series' label hangs above its own
 * mark and the crowding is between CATEGORIES, which `neighbourFontSizes` handles.
 *
 * Shrink, then drop, and nothing moves — as everywhere else. Two series whose
 * values nearly coincide cannot both be labelled at any size, and that is the
 * honest answer: their marks are on top of each other too, so a number beside
 * them names neither.
 */
function comboRowFontSizes(
  ov: Pick<ComboOverlay, "plan" | "H" | "pointFs" | "labelOnAll" | "toYs" | "pointText">,
  nCats: number,
): number[][] {
  const { lines } = ov.plan;
  const { H, pointFs, toYs, pointText } = ov;
  const blank = lines.map((s) => s.values.map(() => pointFs));
  if (!ov.labelOnAll || pointFs <= 0 || lines.length < 2) return blank;
  // Sideways they keep their size and are moved apart: `separateSidewaysLabels`.
  if (H && lines.length <= MAX_SEPARATED && lines.length * nCats <= MAX_LABELS) return blank;
  const out = lines.map((s) => s.values.map(() => 0));
  for (let c = 0; c < nCats; c++) {
    // Every series that labels this category, ordered along the axis their
    // labels are spread over: x sideways (they sit on one row), y upright
    // (they sit in one column, above their own marks).
    const here = lines
      .map((s, li) => ({ li, v: s.values[c] }))
      .filter((e): e is { li: number; v: number } => e.v != null)
      .map((e) => ({ li: e.li, q: toYs[e.li](e.v), em: textWidth(pointText(e.li, c, e.v), 1) }))
      .sort((a, b) => a.q - b.q);
    for (let i = 0; i < here.length; i++) {
      const me = here[i];
      // SIDEWAYS: only the neighbour to the RIGHT, and only my own width.
      // Every label starts AT its mark and runs rightward, so what must fit
      // between two marks is the LEFT label's width — mine. Constraining a
      // label by its left neighbour's width was the first version: it shrinks
      // the wrong label, since the left one is the one in the way.
      //
      // UPRIGHT: the labels share their category's x and are stacked by value,
      // so what must fit between two marks is a LINE HEIGHT. `q` ascends down
      // the canvas here, so the neighbour that matters is the next one down.
      // Anchored on the MARKS rather than the drawn label tops, which each sit
      // 1.65 of their own size above their mark — a bound that depended on the
      // size it is computing could not be solved in one pass, and the mark gap
      // is the same number for equal sizes and conservative for unequal ones.
      const next = here[i + 1];
      const room = next ? Math.abs(next.q - me.q) : Infinity;
      out[me.li][c] = next ? bandFontSize(pointFs, room, H ? me.em : 1.4) : pointFs;
    }
  }
  return out;
}

/**
 * Builds the overlay's shared state over the laid-out base chart. `lineToY` is the map
 * the lines share: the base chart's own, or the secondary axis's.
 */
export function comboOverlay(
  cfg: ChartConfig,
  style: ChartStyle,
  decor: Decorations,
  plan: ComboPlan,
  result: LayoutResult,
  lineToY: (v: number) => number,
): ComboOverlay {
  const { anchors, nodes } = result;
  const H = !!cfg.horizontal;
  const fs = style.fontSize;
  const rowPitch =
    anchors.categoryX.length > 1 ? Math.abs(anchors.categoryX[1] - anchors.categoryX[0]) : anchors.plot.h;
  const lineFmts = comboLineFormats(cfg, plan.lines, plan.independent);
  const ov = {
    cfg,
    style,
    decor,
    plan,
    result,
    H,
    pointFs: H ? bandFontSize(fs, rowPitch, 1.4) : fs,
    rowPitch,
    toYs: comboLineScales(plan.lines, plan.independent, H, anchors.plot, lineToY),
    lineFmts,
    labelOnAll: !!decor.segmentLabels || plan.independent,
    pointText: comboPointText(cfg, decor, plan.lines, lineFmts),
    gutterExtras: [],
    spareExtras: [],
    homeless: [],
    names: ownNamePlacer(nodes, cfg, style, decor),
  };
  return { ...ov, rowFs: comboRowFontSizes(ov, anchors.categoryX.length) };
}

/**
 * How big each of line `li`'s point labels may be, given the ones beside it.
 * Zero means there is no room and the label is not drawn, which is the same
 * "no room" answer `pointFs` and `uprightPointFs` already give.
 *
 * WHY THIS EXISTS. Upright, a point label is centred on its mark and its only
 * fits were VERTICAL — the band between the title and the mark — plus a
 * horizontal clamp to the plot's edge. Neither can see the label one category
 * across. With four or six categories that never showed; at twenty-four it is
 * 306 of this project's remaining text overlaps, every one of them a number
 * drawn through the number beside it.
 *
 * The room a label really has is the CATEGORY PITCH, shared with whichever
 * neighbour is closer, and the pair clears when their half-widths together
 * fit the gap between their marks. Expressed through `bandFontSize` so the
 * legibility floor is the one every other fit in this engine uses.
 *
 * Sideways this stays untouched: there the labels sit BESIDE their marks, one
 * per row, and `pointFs` is already fitted to the row pitch. The crowding is
 * a property of the direction the categories run in, so the fix belongs on
 * one axis only.
 *
 * SHRINK, THEN DROP, and nothing moves — the same order the pie's and the
 * radar's names take. `resolveLabelCollisions` would be the other candidate
 * and it is the wrong one twice over: it moves labels VERTICALLY, which does
 * not answer a horizontal collision, and a point label nudged off its mark
 * names the wrong category.
 */
function neighbourFontSizes(ov: ComboOverlay, s: Series, li: number): number[] {
  const { H, pointFs, pointText } = ov;
  if (H) return s.values.map(() => pointFs);
  const { categoryX } = ov.result.anchors;
  const drawn = s.values.map((v, c) => v != null && c < categoryX.length);
  // Width at one point, so the pair constraint solves for size directly:
  // two centred labels clear when their half-widths together fit the gap,
  // i.e. size <= 2 * gap / (emWidth(a) + emWidth(b)).
  const em = s.values.map((v, c) => (drawn[c] ? textWidth(pointText(li, c, v as number), 1) : 0));
  return s.values.map((_v, c) => {
    if (!drawn[c]) return 0;
    let worst = Infinity;
    for (const j of [prevDrawn(drawn, c), nextDrawn(drawn, c)]) {
      if (j < 0) continue;
      const gap = Math.abs(categoryX[j] - categoryX[c]);
      worst = Math.min(worst, bandFontSize(pointFs, 2 * gap, em[c] + em[j]));
    }
    // A lone point has no neighbour to yield to.
    return worst === Infinity ? pointFs : worst;
  });
}

/**
 * The label of line `li`'s point `pt` at category `c`, or null where the room cannot
 * carry one. `r` is the marker's radius, `neighbourFs` this line's per-category cap
 * from `neighbourFontSizes`.
 */
function comboPointLabel(
  ov: ComboOverlay,
  li: number,
  c: number,
  v: number,
  pt: { x: number; y: number },
  r: number,
  neighbourFs: number[],
): TextNode | null {
  const { cfg, style, plan, H, pointFs, rowFs, lineFmts } = ov;
  const { anchors } = ov.result;
  const fs = style.fontSize;
  const color = seriesColor(style, plan.cols.length + li, plan.lines[li].color);
  // The room a beside-the-mark label actually has, capped at the 60pt it
  // always used, and measured to the PLOT's right edge rather than the
  // canvas. Measuring to `cfg.width` merely moved the collision: the label
  // came off the category names on the left and landed on the totals strip
  // on the right, which `computeFrameHorizontal` reserves outside the plot.
  // A clamp moves a label whether or not the destination is free — the
  // lesson the CAGR caption already cost this repo — so the bound is the
  // room inside the plot. A label that cannot fit there goes to the LEFT of its
  // mark, as every other sideways point label does (`labelBesidePoint`), and
  // is not drawn only if neither side holds it.
  //
  // "Not drawn" used to be the whole answer, and it lost the one label a
  // sideways combo cannot spare: the point at the scale maximum IS the plot's
  // right edge, and a Pareto's cumulative line always ends at 100 — so a
  // horizontal Pareto drew 50, 80, 95 and no 100, and `[12, 30]` kept the 12
  // and lost the 30 (so did 29.5; 29 was kept). The line family flipped these
  // on 2026-10-24 on the rule that an overlapping label still reads where a
  // dropped one does not; this emitter was the sibling that was missed.
  const plotRight = anchors.plot.x + anchors.plot.w;
  const comboText = ov.pointText(li, c, v);
  // The 60pt it always used is a NUMBER's box. The label can be a name now (see
  // `comboPointText`), and capped at 60 a "Packaging damage" that fits the room
  // beside its mark was not drawn at all: the cap decided that, not the room.
  // So a label that carries a name is as wide as the name needs. The plain
  // number keeps exactly the box it had, which is the only reason this is
  // asked of the text and not of `Math.max(60, ink)` for every label: a number
  // wider than 60pt (six digits at 20pt) is dropped by that cap today, and
  // whether it should be is not this change's to decide.
  const labelCap = comboText === formatNumber(v, lineFmts[li]) ? 60 : Math.max(60, textWidth(comboText, rowFs[li][c]));
  const comboLabelW = Math.max(0, Math.min(labelCap, plotRight - (pt.x + r + 2)));
  // Bounded by the plot on BOTH sides: left of it are the category names, which
  // is the collision the right bound exists to avoid, one edge over.
  const beside = H ? labelBesidePoint(pt.x, comboText, rowFs[li][c], r + 2, plotRight, comboLabelW) : null;
  const besideFits =
    beside != null &&
    (beside.align === "right"
      ? pt.x - (r + 2) - textWidth(comboText, rowFs[li][c]) >= anchors.plot.x
      : comboLabelW >= textWidth(comboText, rowFs[li][c]));
  // Upright the label hangs above the mark, so the room it has is whatever
  // is over the mark — `pt.y * (1 / 1.3)` is where its top ink lands.
  // Upright the label hangs above its mark AND sits between the marks either
  // side of it, so it has to clear both — the smaller of the two bounds is
  // the one it can actually take.
  const uprightPointFs = Math.min(
    aboveMarkFontSize(fs, pt.y, titleInkBottom(cfg, style), 1.3),
    neighbourFs[c],
    rowFs[li][c],
  );
  if (!(
    ov.labelOnAll &&
    pointFs > 0 &&
    (H ? rowFs[li][c] >= MIN_LABEL_FS && besideFits : uprightPointFs >= MIN_LABEL_FS)
  ))
    return null;
  // Categories run down a bar chart, so a label ABOVE its point would sit
  // on the neighbouring category's row; put it beside the mark instead.
  return beside
    ? {
        kind: "text",
        // Bounded by the room beside the mark, not a fixed 60pt box clamped
        // to `cfg.width - 60`. On a 60pt-wide chart that clamp evaluates to
        // x=0 and the label spans the whole frame, landing on the category
        // names down the left — the label placed beside its mark to avoid
        // the neighbouring ROW, put on the neighbouring COLUMN instead.
        x: beside.x,
        y: pt.y - rowFs[li][c] * 0.7,
        w: beside.w,
        h: rowFs[li][c] * 1.4,
        text: comboText,
        fontSize: rowFs[li][c],
        color: plan.independent ? color : style.text,
        align: beside.align,
        valign: "middle",
        name: `combo-label-${li}-${c}`,
      }
    : {
        kind: "text",
        x: pt.x - 30,
        // Upright, the label sits ABOVE its mark and the only thing over
        // a mark near the top of the plot is the edge of the chart: at
        // 32pt it was drawn 36pt above the top of an 80x60 chart. Fitted
        // to the band the mark actually leaves, and not drawn at all
        // below the legibility floor — `uprightPointFs` is 0 there, which
        // is the same "no room" answer the row fit gives sideways.
        y: pt.y - uprightPointFs * 1.65,
        w: 60,
        h: uprightPointFs * 1.4,
        text: comboText,
        fontSize: uprightPointFs,
        color: plan.independent ? color : style.text,
        align: "center",
        valign: "bottom",
        name: `combo-label-${li}-${c}`,
      };
}

/**
 * The name at the end of line `li`, whose last drawn point is `end`: drawn here, or
 * handed to the gutter spread (`ov.gutterExtras`) where the strip is merged.
 */
function comboLineName(ov: ComboOverlay, s: Series, li: number, end: { x: number; y: number }, color: string): void {
  const { cfg, style, plan, H, rowPitch, pointFs, names } = ov;
  const { anchors, nodes } = ov.result;
  const fs = style.fontSize;
  const shown = printedSeriesName(s);
  // The combo line's own series label, with the gutter fit `seriesLabelNodes`
  // now does for the column one — this is the same node under a different
  // name, and it overflowed the same way.
  // Same missing gutter as the secondary axis: a plot that reaches the
  // canvas edge left this strip ONE POINT wide, so the fit below shrank the
  // name to nothing. Take a readable strip at the edge instead — it names a
  // line whose end point is right there, so a little overlap costs less than
  // the name does.
  //
  // The floor is LOAD-BEARING on real configs, not just on thumbnails: the
  // showcase's combo slide has a plot that reaches the right edge, and
  // removing it dropped "Margin %" from that deck outright. Measure this on
  // more than `sampleConfig("combo")` before touching it.
  const gutter = cfg.width - (anchors.plot.x + anchors.plot.w) - 4;
  // Use the REAL gutter when it is wide enough to hold a readable name, and
  // fall back to the overhanging strip only when it is not. The floor was
  // being taken even where a perfectly good gutter existed, so this label
  // stayed at the chart font and was drawn across the column series labels
  // that share the same margin — two names for two different series, on top
  // of each other.
  // Sideways the name has the plot to itself between two rows, so it is as wide as it needs, up to half the chart.
  const lw = H
    ? Math.max(80, Math.min(cfg.width / 2, textWidth(shown, fs) + 4))
    : gutter >= MIN_LABEL_FS * 3
      ? gutter
      : Math.max(fs * 3.4, gutter);
  const lx = H
    ? Math.max(0, Math.min(end.x - lw / 2, cfg.width - lw))
    : Math.max(0, Math.min(anchors.plot.x + anchors.plot.w + 4, cfg.width - lw));
  // Sideways this name sits ON the plot beside the line's last point, and it
  // was the one label there still drawn at the full chart font: at 18pt on a
  // 120x90 bar chart every number around it had been fitted to the row and
  // shrunk to 6.7pt while "Margin %" stayed at 18 and was drawn across four
  // of them. It takes the same row bound as the point labels it sits among —
  // `pointFs` — and is not drawn at all when the row cannot carry it.
  // Upright it keeps `fs` exactly, so nothing there moves.
  // Half the row, not the whole of it: the point labels own their rows, and
  // this name sits BETWEEN two of them (`horizontalNameY` puts it under the
  // line's last point, which is another category's row). At the full row
  // bound it still met the neighbours' numbers on a 120x90 bar chart; at
  // half it clears them, and where half a row is unreadable the name is not
  // drawn — a line whose name cannot be read is still the line the legend
  // names, and `collide.ts` has nowhere to move this one sideways: every row
  // above it is occupied.
  // Sideways: the CLEAR AIR between two rows' own labels, not a share of the
  // pitch. Every row carries a category name and a total, both centred on
  // it, so what the line's name actually has is the pitch less the height of
  // one of those labels — and where that is not a readable size, the name is
  // not drawn. At 32pt on a 200x150 chart the rows are 16pt apart and their
  // numbers are 12pt of that, which is the case this is measuring: there is
  // no position for it, so no size for it either.
  const nameFs = H ? bandFontSize(fs, Math.max(0, rowPitch - pointFs * 1.4), 1.05) : fs;
  let lf = nameFs;
  while (lf > MIN_LABEL_FS && textWidth(shown, lf) > lw) lf = Math.max(MIN_LABEL_FS, lf - 0.5);
  let nameY = H
    ? horizontalNameY(end.y, nameFs, cfg.height, rowPitch)
    : uprightNameY(end.y, fs, cfg.height, titleInkBottom(cfg, style));
  /**
   * UPRIGHT, WHERE THE GUTTER IS MERGED, THIS NAME IS NOT DRAWN HERE AT ALL —
   * it is handed to the gutter layout and spread with the column names,
   * in one pass over every name in the strip. See `gutterExtras`.
   *
   * Sideways it stays: there the name sits ON the plot beside the line's last
   * point, in a row of its own, and shares nothing with the column names.
   *
   * AND IT STAYS WHERE THE MERGE DOES NOT RUN. The merge needs an upright
   * chart whose base published where its names were anchored — only
   * `layoutColumns` does, so a waterfall, mekko or area base has nothing to
   * merge with — and one that does not carry the secondary axis in the same
   * strip, for the reason given at the spread. This test was `if (!H)`,
   * which handed the name of every upright combo to a spread that then
   * refused those, so a secondary axis, a pareto, and a 100%, mekko,
   * waterfall or area base never drew the line's name at all: six slides of
   * the shipped deck. The loop that collects the names and the gate that
   * emits them have to be one test, and now the gate is "something was
   * collected".
   */
  const extra: GutterName = {
    name: shown,
    color,
    y: end.y,
    nodeName: `combo-series-label-${li}`,
  };
  if (!H && !plan.secondary && anchors.seriesLabelAnchors) {
    ov.gutterExtras.push(extra);
    return;
  }
  if (!H && anchors.seriesLabelAnchors) ov.spareExtras.push(extra);
  /** The name at `y`, drawn at size `f`; false where another line's name leaves it no place there. */
  const emitName = (y: number, f: number, onBars = false): boolean => {
    const nameNode: TextNode = {
      kind: "text",
      x: lx,
      // Sideways the name sits BELOW the line's last point, and the floor at 0
      // was the only bound it had: `end.y` is wherever that point landed, so
      // on a short frame the whole label was drawn past the foot of the chart
      // — y 91.5 with a 14pt box on a 90pt canvas, and the same at 300x60 and
      // 200x150, all at the DEFAULT font. Off the chart is onto whatever sits
      // under it on the slide, since neither PowerPoint renderer clips.
      // Bounded at both ends now; `combo-series-label-` is movable, so
      // de-collision can still lift it off whatever it lands on.
      y,
      w: lw,
      h: nameFs * 1.4,
      text: clipToWidth(shown, f, lw),
      fontSize: f,
      color: style.text,
      align: H ? "center" : "left",
      valign: "middle",
      name: `combo-series-label-${li}`,
    };
    if (H && !stepAsideOfNames(nameNode, nodes, end.x, cfg, (rowPitch - pointFs * 1.4 - f * 1.25) / 2, onBars))
      return false;
    nodes.push(nameNode);
    if (!H) names.book(nameNode, end.y, li);
    return true;
  };
  /**
   * UPRIGHT, WHERE THE NAME DRAWS ITSELF, IT STANDS WHERE NOTHING ELSE DOES.
   * See `uprightNameSlot`. A name with no such place at its size is homeless:
   * the strip is laid out in one pass below if it can be, and if it cannot the
   * name is made smaller until it fits somewhere, and left out only if there
   * is nowhere at the smallest size either.
   */
  if (!H && nameY != null) {
    const natural = nameY;
    const stands = (from: number, to: number) => names.slot(natural, end.y, li, shown, from, to, lx, lw);
    nameY = stands(lf, lf)?.y ?? null;
    if (nameY == null)
      ov.homeless.push(() => {
        const hit = stands(lf - 0.5, MIN_LABEL_FS);
        if (hit) emitName(hit.y, hit.f);
      });
  }
  /**
   * WHERE THE LEGEND ALREADY NAMES THIS SERIES, the name at the end of the
   * line is said twice and yields to whatever it collides with.
   *
   * TRIED ONCE BEFORE AND REVERTED, on the same reasoning, because the
   * premise was false: a combo's legend did not contain its lines at all, so
   * the rule dropped a line's only identification. Fixing the legend to name
   * every series it draws is what makes this available — and the ordering
   * matters, because a rule that is right only after another fix looks
   * identical to a rule that is wrong.
   *
   * BY NAME, never by "a legend exists" — and that distinction is EQUIVALENT
   * TODAY, which is worth writing down rather than deleting. `legendRow`
   * wraps rather than truncating, and `horizontalLegendFits` refuses the
   * whole legend or none of it, so a drawn legend currently holds every
   * entry and the two checks agree. A mutant reducing this to "a legend
   * exists" passes the suite.
   *
   * It stays by name because it is the honest statement of the rule, and
   * because the first attempt at this rule was reverted for precisely the
   * case the loose check cannot see: a legend that names some series and not
   * others. Nothing produces one now; the day something does, this is what
   * keeps a line from losing its only name.
   *
   * Upright there is no legend at all — `decor.seriesLabels` draws the
   * column series' names down the right margin instead — so nothing is said
   * twice and every name stays. Yield what is said twice, keep what is said
   * once.
   */
  const nameBox = { x: lx, y: nameY ?? 0, w: lw, h: nameFs * 1.4 };
  if (nameFs <= 0 || nameY == null || legendNamesItAndSomethingIsInTheWay(nodes, shown, nameBox)) return;
  // Smaller where it has no place at its size, and over a bar's edge only where it has none at any.
  const step = Math.max(1, lf / 24);
  const least = plan.lines.length <= MAX_SEPARATED ? NAME_FLOOR : lf;
  for (let f = lf; f === lf || f >= least; f -= step) if (emitName(nameY, f)) return;
  emitName(nameY, lf, true);
}

/** Draws line (or marker series) `li` over the base chart: its segments, markers, point labels and name. */
export function drawComboLine(ov: ComboOverlay, s: Series, li: number): void {
  const { cfg, style, decor, plan, H } = ov;
  const { anchors, nodes } = ov.result;
  const color = seriesColor(style, plan.cols.length + li, s.color);
  const toY = ov.toYs[li];
  // A marker series is this same overlay minus the connecting segments: the
  // values are per-category facts (a benchmark, a target, a consensus), and a
  // line between them would claim they interpolate. The mark is a little
  // larger, since it has no line to carry it.
  const markersOnly = s.type === "marker";
  const neighbourFs = neighbourFontSizes(ov, s, li);
  // A line adds a segment, a marker and a label per category (~12,000 nodes for one 4096-category series), so
  // the node budget is asked here and again once per category below, not once per series.
  checkNodeBudget(nodes.length, nodes);
  /** Point for a value at a category, in the base chart's orientation. */
  const pointAt = (q: number, c: number) => (H ? { x: q, y: anchors.categoryX[c] } : { x: anchors.categoryX[c], y: q });

  const fills = new FillIndex(nodes);
  let prev: { x: number; y: number } | null = null;
  let last: { x: number; y: number } | null = null;
  for (const [c, v] of s.values.entries()) {
    checkNodeBudget(nodes.length, nodes);
    if (v == null || c >= anchors.categoryX.length) {
      prev = null;
      continue;
    }
    const pt = pointAt(toY(v), c);
    if (prev && !markersOnly)
      nodes.push({
        kind: "line",
        x1: prev.x,
        y1: prev.y,
        x2: pt.x,
        y2: pt.y,
        stroke: color,
        strokeWidth: 2,
        name: `combo-line-${li}-${c}`,
      });
    // Shrunk where the frame's edge is closer than the marker's own half
    // extent, and dropped below a point of it — see `markInFrame`.
    const r = markInFrame(cfg, pt.x, pt.y, markersOnly ? 3.2 : 2.4);
    if (r > 0)
      nodes.push({
        kind: "rect",
        x: pt.x - r,
        y: pt.y - r,
        w: r * 2,
        h: r * 2,
        fill: color,
        stroke: style.background,
        strokeWidth: 1,
        name: `combo-marker-${li}-${c}`,
      });
    // `pointFs` is 0 when the row is too thin to carry a legible label, which
    // is the same "no room" answer the label placers give elsewhere — drawn
    // anyway it would be a zero-size font, which OOXML rejects.
    const label = inkOverFill(comboPointLabel(ov, li, c, v, pt, r, neighbourFs), fills);
    if (label) {
      const after = s.values[c + 1];
      const next = after != null && c + 1 < anchors.categoryX.length ? pointAt(toY(after), c + 1) : null;
      if (!H && !markersOnly && plan.lines.length === 1) underItsDip(label, pt, [prev, next], anchors.columnTop[c]);
      nodes.push(label);
    }
    prev = pt;
    last = pt;
  }
  if (decor.seriesLabels && last != null) comboLineName(ov, s, li, last, color);
}

/**
 * At a dip both arms of the line run through a wide number over the point. It goes under the point, as on a line chart, where
 * the column (its top at `columnTop`) leaves room for it and for the column's own total.
 */
function underItsDip(
  label: TextNode,
  pt: { x: number; y: number },
  arms: ({ x: number; y: number } | null)[],
  columnTop: number,
): void {
  const ends = arms.filter((p) => p != null);
  if (!ends.length || ends.some((p) => p.y > pt.y)) return;
  const ink = tightBox(label);
  const core = { x: ink.x + 1, y: ink.y, w: ink.w - 2, h: ink.h * 0.8 };
  if (!ends.some((p) => lineMeetsBox({ x1: pt.x, y1: pt.y, x2: p.x, y2: p.y }, core))) return;
  const top = pt.y + label.fontSize * 0.3;
  if (top + ink.h + label.fontSize * 1.6 > columnTop) return;
  label.y += top - ink.y;
}

/**
 * A line's value label keeps the chart's ink (or its series colour) — unless its
 * ink sits on a column or marker fill that ink cannot be read on (under 3:1: a
 * #0b0b0b label on a violet column was 2.30:1, 1.27:1 on the dark palette). It
 * then takes the ink that fill calls for. Only a label drawn over a fill is
 * touched, and only when the ink it has fails there.
 */
function inkOverFill(label: TextNode | null, fills: FillIndex): TextNode | null {
  if (!label) return label;
  const b = tightBox(label);
  const fill = fills.fillAt(b.x + b.w / 2, b.y + b.h / 2);
  if (fill && contrastRatio(label.color as string, fill) < 3) label.color = contrastInk(fill);
  return label;
}
