/**
 * The overlay of a combo: line and marker series drawn over the base chart, with their point labels and names.
 */
import type { ChartConfig, ChartStyle, Decorations, LayoutAnchors, NumberFormat, Series } from "../types";
import { differenceArrowEnd } from "./combo-axis";
import { extraLinesHeight, inkLines, lineCount, textWidth, type SceneNode, type TextNode } from "../scene";
import { inkOnCanvas } from "../color";
import { clipToWidth } from "../elements";
import { formatNumber, niceTicks, resolveFormat, shareDecimals, valueLabelFormat } from "../format";
import { seriesColor } from "../style";
import { checkNodeBudget } from "../node-budget";
import {
  titleInkBottom,
  aboveMarkFontSize,
  pointLabelLines,
  labelBesidePoint,
  pointLabelBox,
  pointLabelNumber,
  pointLabelText,
  bandFontSize,
  drawsLogAxis,
  markInFrame,
  MIN_LABEL_FS,
  printedSeriesName,
} from "./frame";
import type { LayoutResult } from "./column";
import type { ComboPlan } from "./combo-base";
import { lineNumberFormat } from "./combo-axis";
import { MAX_LABELS, MAX_SEPARATED, underZero } from "./line-labels";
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

/**
 * The nearest drawn category before / after `c`, or -1. A line skips its gaps (a null value draws no mark and no label), so
 * the neighbouring label is not `c - 1`.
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
 * Everything the overlay of a combo needs once, so each line and each point label can be drawn from it: the base chart's
 * result and what was settled about the lines' scales, formats and label sizes.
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
  /** Where the base chart's zero line stands on the value axis, or NaN where it drew none. */
  zero: number;
  /**
   * The size a line's point labels are drawn at. Sideways a label is centred on its category's ROW in a box `fs * 1.4` tall,
   * so it is bound by the row pitch; upright it sits above its point and this is `fs`.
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
  /** The number that text ends with after a name (`TextNode.number`). */
  pointNumber: (li: number, v: number) => string | undefined;
  /** Upright line names, collected for one shared spread down the gutter. */
  gutterExtras: GutterName[];
  /**
   * Where the merge does not run (a secondary axis shares the strip), each line draws its own name, and every name is ALSO kept
   * here so that if one finds nowhere to stand the strip can still be laid out in one pass (see `uprightNameSlot`).
   */
  spareExtras: GutterName[];
  /** What each homeless name does if the strip cannot be laid out in one pass: shrink into whatever room there is. */
  homeless: (() => void)[];
  names: ReturnType<typeof ownNamePlacer>;
}

/**
 * The text of line `li`'s label at category `c`, as the pane's "Label content" writes every point label
 * (`pointLabelText`). ONE function, because the fits measure this text and the emitter draws it, and a fit that measures a
 * label the chart does not draw cuts a number.
 *
 * A list with nothing a point can print (a share is a column's, not a point's; `[]` is "no parts") keeps the value: it is the
 * only setting these labels share with the columns, and on independent axes it is how the real values are read.
 */
function comboPointText(
  cfg: ChartConfig,
  decor: Decorations,
  lines: Series[],
  lineFmts: NumberFormat[],
): Pick<ComboOverlay, "pointText" | "pointNumber"> {
  const fmtOf = (li: number, v: number) => {
    const fmt = lineFmts[li];
    // A Pareto's line is a running share: 99.6% is not "100%" two columns before the last.
    if (!cfg.pareto) return fmt;
    return { ...fmt, decimals: shareDecimals(v / 100, fmt.decimals === "auto" ? 0 : fmt.decimals) };
  };
  return {
    pointText: (li, c, v) =>
      pointLabelText(decor, v, printedSeriesName(lines[li]), cfg.data.categories[c], fmtOf(li, v)) ||
      formatNumber(v, fmtOf(li, v)),
    pointNumber: (li, v) => pointLabelNumber(decor, v, fmtOf(li, v)),
  };
}

/**
 * One precision per series when the series have their own axes. A single format resolved over every line is right for a
 * shared axis, where the points are read against one tick strip. With `combo.lineAxes: "independent"` each line is zoomed to
 * its own range and no numeric axis is drawn, and a union format resolves from the LARGEST series, so a small series would
 * lose every digit. A shared-axis combo keeps the one format its ticks are labelled in. An explicit `numberFormat.decimals`
 * wins either way.
 */
function comboLineFormats(cfg: ChartConfig, { lines, independent, secondary }: ComboPlan): NumberFormat[] {
  // On the columns' own axis the lines' numbers follow its rule for a logarithmic one.
  const logs = drawsLogAxis(cfg) && !secondary;
  const fmt = valueLabelFormat(
    lines.flatMap((s) => s.values.filter((v): v is number => v != null)),
    lineNumberFormat(cfg),
    logs,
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
 * Each line's value→coordinate map, hoisted out of the draw loop because the sideways row fit needs to know where EVERY
 * series lands at a category before any is drawn; deriving it twice would let a fit measure a label the chart does not draw.
 */
function comboLineScales(
  lines: Series[],
  independent: boolean,
  H: boolean,
  plot: LayoutAnchors["plot"],
  lineToY: (v: number) => number,
): ((v: number) => number)[] {
  return lines.map((s) => {
    // Independent axis: zoom this line to its own nice-ticked [min,max] so its shape shows whatever its units.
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
 * Sideways, how big each point label may be given the OTHER SERIES' labels on the same category row, on a chart with more
 * lines or labels than are moved apart. Zero means it is not drawn.
 *
 * `pointFs` bounds a label by the row pitch, which is no bound for ten labels along one row, positioned by value. Upright
 * this does not arise: each label hangs above its own mark and the crowding is between categories (`neighbourFontSizes`).
 *
 * Shrink, then drop, and nothing moves. Two series whose values nearly coincide cannot both be labelled at any size, and
 * their marks are on top of each other too, so a number beside them names neither.
 */
function comboRowFontSizes(
  ov: Pick<ComboOverlay, "plan" | "H" | "pointFs" | "labelOnAll" | "toYs" | "pointText">,
  nCats: number,
): number[][] {
  const { lines } = ov.plan;
  const { H, pointFs, toYs, pointText } = ov;
  const blank = lines.map((s) => s.values.map(() => pointFs));
  if (!ov.labelOnAll || pointFs <= 0 || lines.length < 2) return blank;
  // Few enough to be told apart, they keep their size and are moved: `separateSidewaysLabels`, `separatePointLabels`.
  if (lines.length <= MAX_SEPARATED && lines.length * nCats <= MAX_LABELS) return blank;
  const out = lines.map((s) => s.values.map(() => 0));
  for (let c = 0; c < nCats; c++) {
    // Every series that labels this category, ordered along the axis their
    // labels are spread over: x sideways (they sit on one row), y upright
    // (they sit in one column, above their own marks).
    const here = lines
      .map((s, li) => ({ li, v: s.values[c] }))
      .filter((e): e is { li: number; v: number } => e.v != null)
      .map((e) => ({
        li: e.li,
        q: toYs[e.li](e.v),
        em: textWidth(pointText(e.li, c, e.v), 1),
      }))
      .sort((a, b) => a.q - b.q);
    for (let i = 0; i < here.length; i++) {
      const me = here[i];
      // SIDEWAYS: only the neighbour to the RIGHT, and only my own width: every label starts AT its mark and runs rightward, so
      // what must fit between two marks is the LEFT label's width.
      //
      // UPRIGHT: the labels share their category's x and are stacked by value, so what must fit between two marks is a line
      // height. `q` ascends down the canvas, so the neighbour that matters is the next one down. Anchored on the MARKS, not the
      // drawn label tops (1.65 of their own size above), because a bound that depends on the size it computes cannot be solved
      // in one pass.
      const next = here[i + 1];
      const room = next ? Math.abs(next.q - me.q) : Infinity;
      out[me.li][c] = next ? bandFontSize(pointFs, room, H ? me.em : 1.4) : pointFs;
    }
  }
  return out;
}

/** Where the zero line stands: its y upright, its x sideways. */
function zeroLineAt(nodes: readonly SceneNode[], H: boolean): number {
  const line = nodes.find((n) => n.name === "baseline");
  return line?.kind === "line" ? (H ? line.x1 : line.y1) : NaN;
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
  const lineFmts = comboLineFormats(cfg, plan);
  const ov = {
    cfg,
    style,
    decor,
    plan,
    result,
    H,
    zero: zeroLineAt(nodes, H),
    pointFs: H ? bandFontSize(fs, rowPitch, 1.4 + extraLinesHeight(lineLabelLines(cfg, decor, plan.lines), 1)) : fs,
    rowPitch,
    toYs: comboLineScales(plan.lines, plan.independent, H, anchors.plot, lineToY),
    lineFmts,
    labelOnAll: !!decor.segmentLabels || plan.independent,
    ...comboPointText(cfg, decor, plan.lines, lineFmts),
    gutterExtras: [],
    spareExtras: [],
    homeless: [],
    names: ownNamePlacer(nodes, cfg, style, decor),
  };
  return { ...ov, rowFs: comboRowFontSizes(ov, anchors.categoryX.length) };
}

/** The lines the tallest point label of the lines `lines` draws on (`pointLabelLines`). */
const lineLabelLines = (cfg: ChartConfig, decor: Decorations, lines: readonly Series[]): number =>
  pointLabelLines(decor, lines.map(printedSeriesName), cfg.data.categories);

/**
 * How big each of line `li`'s point labels may be, given the ones beside it. Zero means there is no room and the label is
 * not drawn, the same answer `pointFs` and `uprightPointFs` give.
 *
 * Upright, a point label is centred on its mark, and the vertical fits cannot see the label one category across, so with many
 * categories numbers are drawn through each other. The room a label has is the CATEGORY PITCH, shared with the closer
 * neighbour: a pair clears when their half-widths together fit the gap between their marks. It goes through `bandFontSize`
 * for the common legibility floor. Sideways this is untouched: labels sit beside their marks, one per row, and `pointFs` is
 * already fitted to the row pitch.
 *
 * Shrink, then drop, and nothing moves: `resolveLabelCollisions` moves labels vertically, which does not answer a horizontal
 * collision, and a point label nudged off its mark names the wrong category.
 */
function neighbourFontSizes(ov: ComboOverlay, s: Series, li: number): number[] {
  const { H, pointFs, pointText } = ov;
  if (H) return s.values.map(() => pointFs);
  const { categoryX } = ov.result.anchors;
  const drawn = s.values.map((v, c) => v != null && c < categoryX.length);
  // Width at one point, so the pair constraint solves for size directly: two centred labels clear when their half-widths
  // together fit the gap, i.e. size <= 2 * gap / (emWidth(a) + emWidth(b)).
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
 * from `neighbourFontSizes`. A cell with a colour of its own is written in it, not bold as on a line chart: here
 * the number stands among the columns' numbers, and the wider writing cut names and cost numbers their places.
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
  const { cfg, style, plan, H, pointFs, rowFs } = ov;
  const { anchors } = ov.result;
  const fs = style.fontSize;
  const color = seriesColor(style, plan.cols.length + li, plan.lines[li].color);
  // The room a beside-the-mark label has, capped at 60pt and measured to the PLOT's right edge, not the canvas: past it is
  // the totals strip `computeFrameHorizontal` reserves. A label that cannot fit there goes to the LEFT of its mark, as every
  // sideways point label does (`labelBesidePoint`), and is not drawn only if neither side holds it. That matters at the scale
  // maximum, which IS the plot's right edge (a Pareto's line always ends at 100).
  const plotRight = anchors.plot.x + anchors.plot.w;
  const comboText = ov.pointText(li, c, v);
  const cellColor = plan.lines[li].colors?.[c];
  // As text on the canvas: a highlight too pale to be read there leaves the number in the chart's own ink.
  const plain = plan.independent ? color : style.text;
  // Where the colour does not read, the number keeps what says whose it is.
  const ink = inkOnCanvas(cellColor ?? plain, style.background, inkOnCanvas(plain, style.background, style.text));
  const number = ov.pointNumber(li, v);
  // 60pt is a short number's box; a longer number, or one that carries a name, is as wide as its ink.
  const labelCap = Math.max(60, textWidth(comboText, rowFs[li][c]));
  const comboLabelW = Math.max(0, Math.min(labelCap, plotRight - (pt.x + r + 2)));
  // Bounded by the plot on BOTH sides: left of it are the category names.
  const beside = H ? labelBesidePoint(pt.x, comboText, rowFs[li][c], r + 2, plotRight, comboLabelW) : null;
  const besideFits =
    beside != null &&
    (beside.align === "right"
      ? pt.x - (r + 2) - textWidth(comboText, rowFs[li][c]) >= anchors.plot.x
      : comboLabelW >= textWidth(comboText, rowFs[li][c]));
  // Upright the label hangs above its mark (`pt.y / 1.3` is where its top ink lands) and sits between the marks either side
  // of it, so it takes the smaller of the bounds.
  const uprightPointFs = Math.min(
    aboveMarkFontSize(fs, pt.y, titleInkBottom(cfg, style), 0.3 + inkLines(comboText)),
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
  const under = underZero(pt.y, uprightPointFs, ov.zero, anchors.plot.y + anchors.plot.h);
  // A name with a line break is a number on more lines: the box holds them all, above the mark or beside it.
  const more = extraLinesHeight(lineCount(comboText), beside ? rowFs[li][c] : uprightPointFs);
  const hung = pointLabelBox(pt.x, textWidth(comboText, uprightPointFs) + 4, cfg.width);
  return beside
    ? {
        kind: "text",
        // Bounded by the room beside the mark, not a fixed 60pt box, which on a narrow chart would span the frame and land on the
        // category names.
        x: beside.x,
        // A mekko row can be thinner than its number, at the head or the foot of the chart too.
        y: Math.max(0, Math.min(pt.y - rowFs[li][c] * 0.7 - more / 2, cfg.height - rowFs[li][c] * 1.4 - more)),
        w: beside.w,
        h: rowFs[li][c] * 1.4 + more,
        text: comboText,
        number,
        fontSize: rowFs[li][c],
        color: ink,
        align: beside.align,
        valign: "middle",
        name: `combo-label-${li}-${c}`,
      }
    : {
        kind: "text",
        x: hung.x,
        // Upright the label sits ABOVE its mark, fitted to the band the mark leaves; below the legibility floor
        // `uprightPointFs` is 0 and it is not drawn. Just under the zero line it goes below its mark, as a line's does.
        y: under ? pt.y + uprightPointFs * 0.25 : pt.y - uprightPointFs * 1.65 - more,
        w: hung.w,
        h: uprightPointFs * 1.4 + more,
        text: comboText,
        number,
        fontSize: uprightPointFs,
        color: ink,
        align: "center",
        valign: under ? "top" : "bottom",
        name: `combo-label-${li}-${c}`,
      };
}

/** An upright line's name starts past a difference arrow that stands in its column, where a readable size still fits. */
function pastTheArrow(ov: ComboOverlay, name: string, x: number, w: number): { x: number; w: number } {
  const past = differenceArrowEnd(ov.cfg, ov.decor, ov.result.anchors) + 2;
  if (past <= x + 2 || past + textWidth(name, MIN_LABEL_FS) > ov.cfg.width) return { x, w };
  return { x: past, w: Math.min(w, ov.cfg.width - past) };
}

/**
 * The name at the end of line `li`, whose last drawn point is `end`: drawn here, or
 * handed to the gutter spread (`ov.gutterExtras`) where the strip is merged.
 */
function comboLineName(ov: ComboOverlay, s: Series, li: number, end: { x: number; y: number }): void {
  const { cfg, style, plan, H, rowPitch, pointFs, names } = ov;
  const { anchors, nodes } = ov.result;
  const fs = style.fontSize;
  const shown = printedSeriesName(s);
  // The gutter is the strip right of the plot. A plot that reaches the canvas edge leaves it one point wide, so a readable
  // strip at the edge is taken instead: a little overlap costs less than the name. The floor is LOAD-BEARING on real configs
  // (the showcase's combo slide reaches the right edge), so check more than `sampleConfig("combo")` before touching it.
  const gutter = cfg.width - (anchors.plot.x + anchors.plot.w) - 4;
  // Use the REAL gutter when it is wide enough for a readable name, else the overhanging strip; taking the floor where a good
  // gutter exists drew the name across the column series labels that share the margin.
  // Sideways the name has the plot to itself between two rows, so it is as wide as it needs, up to half the chart.
  const gutterW = H
    ? Math.max(80, Math.min(cfg.width / 2, textWidth(shown, fs) + 4))
    : gutter >= MIN_LABEL_FS * 3
      ? gutter
      : Math.max(fs * 3.4, gutter);
  const atEdge = H
    ? Math.max(0, Math.min(end.x - gutterW / 2, cfg.width - gutterW))
    : Math.max(0, Math.min(anchors.plot.x + anchors.plot.w + 4, cfg.width - gutterW));
  const { x: lx, w: lw } = pastTheArrow(ov, shown, atEdge, gutterW);
  // Sideways this name sits ON the plot beside the line's last point, so it takes the row bound of the point labels it sits
  // among: the CLEAR AIR between two rows' own labels (every row carries a category name and a total, both centred on it),
  // i.e. the pitch less one label's height. Where that is not a readable size the name is not drawn. Upright it keeps `fs`.
  const lines = lineCount(shown);
  const nameFs = H ? bandFontSize(fs, Math.max(0, rowPitch - pointFs * 1.4), 1.05 + extraLinesHeight(lines, 1)) : fs;
  // The box holds every line of the name.
  const boxH = nameFs * 1.4 + extraLinesHeight(lines, nameFs);
  let lf = nameFs;
  while (lf > MIN_LABEL_FS && textWidth(shown, lf) > lw) lf = Math.max(MIN_LABEL_FS, lf - 0.5);
  let nameY = H
    ? horizontalNameY(end.y, nameFs, cfg.height, rowPitch, extraLinesHeight(lines, nameFs))
    : uprightNameY(end.y, fs, cfg.height, titleInkBottom(cfg, style), extraLinesHeight(lines, fs));
  /**
   * UPRIGHT, WHERE THE GUTTER IS MERGED, this name is not drawn here: it is handed to the gutter layout and spread with the
   * column names (`gutterExtras`). Sideways it stays, since there it sits on the plot in a row of its own.
   *
   * It also stays where the merge does not run: the base must have published where its names were anchored (only
   * `layoutColumns` does, so not a waterfall, mekko or area base), and must not carry the secondary axis in the same strip.
   * The test that collects the names and the gate that emits them must be one test.
   */
  const extra: GutterName = {
    name: shown,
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
      // Sideways the name sits BELOW the line's last point, bounded at both ends (`horizontalNameY`); `combo-series-label-` is
      // movable, so de-collision can still lift it off whatever it lands on.
      y,
      w: lw,
      h: boxH,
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
   * UPRIGHT, WHERE THE NAME DRAWS ITSELF, it stands where nothing else does (`uprightNameSlot`). A name with no such place at
   * its size is homeless: the strip is laid out in one pass later if it can be, else the name is made smaller until it fits
   * somewhere, and left out only if there is nowhere at the smallest size.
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
   * WHERE THE LEGEND ALREADY NAMES THIS SERIES, the name at the end of the line is said twice and yields to whatever it
   * collides with. The test is by NAME, not "a legend exists": a legend that names some series and not others must not take a
   * line's only name. Upright there is no legend (the column names stand down the right margin), so every name stays.
   */
  const nameBox = { x: lx, y: nameY ?? 0, w: lw, h: boxH };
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
  // A marker series is this overlay minus the connecting segments: its values are per-category facts (a benchmark, a target),
  // and a line between them would claim they interpolate. Its mark is larger, having no line to carry it.
  const markersOnly = s.type === "marker";
  const neighbourFs = neighbourFontSizes(ov, s, li);
  // A line adds a segment, a marker and a label per category, so the node budget is asked here and once per category below,
  // not once per series.
  checkNodeBudget(nodes.length, nodes);
  /** Point for a value at a category, in the base chart's orientation. */
  const pointAt = (q: number, c: number) => (H ? { x: q, y: anchors.categoryX[c] } : { x: anchors.categoryX[c], y: q });

  let prev: { x: number; y: number } | null = null;
  let last: { x: number; y: number } | null = null;
  for (const [c, v] of s.values.entries()) {
    checkNodeBudget(nodes.length, nodes);
    if (v == null || c >= anchors.categoryX.length) {
      // A gap breaks the line, unless **Bridge gaps** joins its two sides, as on a line chart.
      if (!decor.bridgeGaps) prev = null;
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
    // A cell with a colour of its own is marked in it. Not larger, as on a line chart: here it stands among the columns'
    // numbers, and a point more of it cost a number its place.
    const cellColor = s.colors?.[c];
    const r = markInFrame(cfg, pt.x, pt.y, markersOnly ? 3.2 : 2.4);
    if (r > 0)
      nodes.push({
        kind: "rect",
        x: pt.x - r,
        y: pt.y - r,
        w: r * 2,
        h: r * 2,
        fill: cellColor ?? color,
        stroke: style.background,
        strokeWidth: 1,
        name: `combo-marker-${li}-${c}`,
      });
    // `pointFs` is 0 when the row is too thin for a legible label, and a zero-size font is rejected by OOXML.
    const label = comboPointLabel(ov, li, c, v, pt, r, neighbourFs);
    if (label) nodes.push(label);
    prev = pt;
    last = pt;
  }
  if (decor.seriesLabels && last != null) comboLineName(ov, s, li, last);
}
