import { pushAll, settle, settledSum } from "./agg";
import { categoryAt } from "./authored-number";
import type { ChartConfig, ChartStyle, Decorations, LayoutAnchors, NumberFormat } from "./types";
import { BOLD_INK, contrastInk, textWidth, type SceneNode } from "./scene";
import { cagr, deltaDecimals, formatNumber, formatPercent, resolveFormat, yearsBetween } from "./format";
import { contrastRatio, flatOver, zoneFill } from "./color";
import { arrowEnds, underArrow } from "./growth-arrow";
import { inkBox } from "./band-labels";
import { columnBarStyle } from "./layout/column-legend";
import type { Box } from "./collide";
import { hasPlaceOnAxis, LINE_LABEL_LIFT, MIN_LABEL_FS, printsTotals, titleInkBottom, titleNode } from "./layout/frame";

/**
 * The mean of what was MEASURED, not of what was left after coercion: every layout builds `columnValue` with `?? 0`, so a
 * blank category would count as a zero in the sum AND the denominator (the mean of `[100, null, 200]` is 150, not 100). One
 * definition, shared by the value line and the difference arrow's `fromValueLine` anchor, so a chart carrying both draws
 * one mean.
 *
 * `columnHasData` is optional and absent means every category counts, the right default for a layout whose `columnValue` has
 * no blank to coerce. A waterfall answers it: its level carries across an empty step, which was still not measured.
 */
function meanOfMeasured(a: LayoutAnchors): number | null {
  const measured = a.columnValue.filter((_, i) => (a.columnHasData?.[i] ?? true) && !a.partOfAnother?.[i]);
  // Null where nothing was measured (a combo of lines alone has no columns to average): no line, not one at zero.
  return measured.length ? settledSum(measured) / measured.length : null;
}

/**
 * The format for a DERIVED number drawn beside the chart's own labels (a mean line, a difference) at the finer of two
 * precisions: the one the surrounding data is labelled in, and the one the derived number itself asks for. Both halves are
 * load-bearing:
 *  - the value's own: `formatNumber`'s "auto" ladder stops at two decimals below 1, where `resolveFormat` widens to six, so a
 *    mean of 0.005 over bars labelled 0.0040 / 0.0050 / 0.0060 must not caption itself "Ø 0.01";
 *  - the chart's: a mean is fractional where its columns are whole (a mean of -2.5 over columns labelled in whole numbers
 *    must not read "Ø -3").
 * An authored `decimals` collapses both onto itself and wins. A number the author `typed` keeps its own decimals too, up to
 * three: a target of 99.5 over whole columns must not say "100", and one of 0.5 not "0.50".
 */
function finerFormat(around: number[], value: number, fmt: ChartConfig["numberFormat"], typed = false): NumberFormat {
  const context = resolveFormat(around, fmt);
  const own = resolveFormat([value], fmt);
  const dec = (f: NumberFormat) => (typeof f.decimals === "number" ? f.decimals : 0);
  if (!typed || typeof fmt?.decimals === "number") return { ...context, decimals: Math.max(dec(context), dec(own)) };
  const written = (n: number) => (/e/.test(String(n)) ? Infinity : (String(n).split(".")[1]?.length ?? 0));
  // One smaller than three decimals show needs those that show it: 0.0004 is not "0".
  const shown = Math.max(written(+value.toFixed(3)), Math.min(dec(own), written(value)));
  return { ...context, ownUnderTen: false, decimals: Math.max(dec(context), shown) };
}

/**
 * Where series `si` tops out at category `c`, in value units: the level a SERIES-QUALIFIED decoration (a level arrow, a CAGR
 * arrow, a callout) stands on. Three answers:
 *  - a number: the series has a mark here, drawn at `valueToY(level)`;
 *  - `NaN`: the layout knows this series but has no mark for it here (a line's blank, a combo's line on its own axis), and
 *    a level read as a number would point at nothing;
 *  - `undefined`: the layout publishes no levels, or the index is off the end of them; the decoration keeps its
 *    category-wide anchor.
 */
function levelOf(a: LayoutAnchors, c: number, si: number | undefined): number | undefined {
  return si != null && si >= 0 && a.valueToY != null ? a.seriesLevels?.[c]?.[si] : undefined;
}

/**
 * The named series' own values, where the chart has no value axis to read its level on (100% stacked, Marimekko): the
 * difference is then between those, as a growth arrow's rate is.
 */
function ownValuesOf(cfg: ChartConfig, a: LayoutAnchors, si: number | undefined): (number | null)[] | undefined {
  return si != null && !a.valueToY ? cfg.data.series[si]?.values : undefined;
}

/**
 * Did anything get MEASURED at category `c`? `columnValue` cannot say, since every layout builds it with `?? 0`. An arrow to a
 * blank end is not drawn, rather than printing "-100%" against a zero nobody entered, as a column total is withheld, not
 * printed as "0". Absent `columnHasData` means every category counts.
 */
const categoryMeasured = (a: LayoutAnchors, c: number) => a.columnHasData?.[c] ?? true;

/** Whether this chart draws `v` as a point (a line, dots, lollipops, a range) and there is none: see `hasPlaceOnAxis`. */
const lacksPoint = (cfg: ChartConfig, v: number): boolean =>
  (cfg.kind === "line" || columnBarStyle(cfg.kind, cfg.decorations?.barStyle) !== "bar") && !hasPlaceOnAxis(cfg, v);

/**
 * Does the end of a LEVEL arrow at category `c` stand on a measurement? Asked of the series itself when the layout publishes a
 * level for the series the arrow names (`si` indexes `cfg.data.series`), else of the category. A series with no place on this
 * chart's scale (NaN, see `levelOf`) cannot be pointed at either. Where the marks are points an end with no place on the
 * axis (a zero on a logarithmic one) has no point; a bar stands at the axis' foot.
 */
function levelEndMeasured(cfg: ChartConfig, a: LayoutAnchors, c: number, si: number | undefined): boolean {
  const own = ownValuesOf(cfg, a, si);
  if (own) return Number.isFinite(own[c]);
  const level = levelOf(a, c, si);
  if (lacksPoint(cfg, level ?? a.columnValue[c])) return false;
  if (level === undefined) return categoryMeasured(a, c);
  return Number.isFinite(cfg.data.series[si!]?.values[c]) && !Number.isNaN(level);
}

/**
 * Where one end of a CAGR arrow is anchored, and whether it stands on a measurement. `si` names the series the rate is for, or
 * nothing for the totals.
 *
 * Anchored on the level the series' segment tops out at (`levelOf`), not `valueToY(own value)`: stacked, a segment sits on
 * the series beneath it and its own value is a height with no ink. Where the two agree (clustered, line) nothing moves.
 *
 * MEASURED at both ends, or there is no growth to draw: a blank is not a zero to grow from or to, and a series with no place
 * on this chart's scale (NaN) is the same answer.
 */
function cagrEnd(
  cfg: ChartConfig,
  a: LayoutAnchors,
  c: number,
  si: number | undefined,
): { y: number; measured: boolean } {
  const sVals = si != null ? cfg.data.series[si]?.values : undefined;
  if (!sVals) {
    const measured = categoryMeasured(a, c) && !lacksPoint(cfg, a.columnValue[c]);
    return { y: a.valueToY ? a.valueToY(a.columnValue[c]) : a.columnTop[c], measured };
  }
  const level = levelOf(a, c, si);
  const at = level !== undefined && Number.isFinite(level) ? level : (sVals[c] ?? 0);
  return {
    y: a.valueToY ? a.valueToY(at) : a.columnTop[c],
    measured: Number.isFinite(sVals[c]) && !Number.isNaN(level) && !lacksPoint(cfg, at),
  };
}

/**
 * Do these two categories sit at DIFFERENT places on the chart? A CAGR arrow and a difference arrow both say "between here and
 * there" from `categoryX`. Kinds with no category axis (pie, funnel, treemap and the like) publish a PLACEHOLDER, every
 * category at the middle of the plot, and an arrow between two of them would be a zero-length arrow off the chart's right
 * edge: it is not drawn. The same holds for `{ from: 1, to: 1 }` on an ordinary column chart.
 *
 * A difference arrow anchored at a VALUE LINE (`fromValueLine`) legitimately has both ends on one category (same x,
 * different values), so it asks a slightly different question and does not share this predicate.
 */
function anchorsDiffer(a: LayoutAnchors, from: number, to: number): boolean {
  return a.categoryX[from] !== a.categoryX[to];
}

/** How far the arrowhead reaches back from its tip, in points. */
const ARROW = 5;

/** Where the CAGR arrow stands over the `drawn` chart, its caption, and how much room over the plot it is `short` of. Null when there is none. */
function cagrGeometry(
  cfg: ChartConfig,
  style: ChartStyle,
  decor: Decorations,
  a: LayoutAnchors,
  drawn: readonly SceneNode[],
) {
  const fs = style.fontSize;
  const cagrPair = decor.cagr ? clampPair(decor.cagr, a) : null;
  if (!decor.cagr || !cagrPair || !anchorsDiffer(a, cagrPair.first, cagrPair.last)) return null;
  // The pair arrives oriented (`cleanDecorations` turns an authored reverse pair the right way round), so it is read as it
  // stands: the arrow runs from the start of the period to its end, wherever each now sits on the axis.
  const { from, to } = cagrPair;
  // Per-series CAGR when requested (think-cell computes on totals by default).
  const si = decor.cagr.series;
  const sVals = si != null ? cfg.data.series[si]?.values : undefined;
  const vFrom = sVals ? (sVals[from] ?? 0) : a.columnValue[from];
  const vTo = sVals ? (sVals[to] ?? 0) : a.columnValue[to];
  // "p.a." is per YEAR, so the period count is the years between the two categories where they say so (plain years, or
  // elapsed time on a line chart that spaces its dates by time); elsewhere n is how many steps lie between them.
  const periods =
    (decor.cagr.periods != null && decor.cagr.periods > 0 ? decor.cagr.periods : null) ??
    yearsBetween(cfg.data.categories, cagrPair.first, cagrPair.last, cfg.kind === "line", cfg.numberFormat?.locale) ??
    cagrPair.last - cagrPair.first;
  const rate = a.ranks ? null : cagr(vFrom, vTo, periods);
  // Where each end is anchored, and whether it stands on a measurement (`cagrEnd`).
  const fromEnd = cagrEnd(cfg, a, from, si);
  const toEnd = cagrEnd(cfg, a, to, si);
  if (!fromEnd.measured || !toEnd.measured) return null;
  // Clear of the totals row and a difference arrow when shown, as far as the room allows; `arrowEnds` says what it must clear.
  const wantLift =
    fs * 1.6 +
    (printsTotals(cfg, decor) ? fs * 1.5 : 0) +
    (decor.difference ? fs * 1.2 : 0) +
    (cfg.kind === "line" && decor.segmentLabels ? fs * LINE_LABEL_LIFT : 0);
  const capText =
    rate == null
      ? "CAGR n/a"
      : `${formatPercent(rate, deltaDecimals(rate * 100, 1), true, cfg.numberFormat?.locale)} p.a.`;
  const tNode = titleNode(cfg, style) as { fontSize: number; text: string } | null;
  const [x1, x2] = [a.categoryX[from], a.categoryX[to]];
  // The caption stands over the arrow, and under the title unless it is right of the title's ink.
  const capLeft = (x1 + x2) / 2 - Math.max(90, textWidth(capText, fs, true)) / 2;
  const underTitle = tNode && capLeft < textWidth(tNode.text, tNode.fontSize, true) ? titleInkBottom(cfg, style) : 0;
  const overTitle = Math.max(underTitle, a.namesFoot ?? 0);
  // The axis title of a pinned scale stands over the arrow's row (`unitLeads`), where there was room for that.
  const unit = decor.plotKept ? drawn.find((n) => n.name === "value-axis-title") : undefined;
  const unitFoot = unit?.kind === "text" ? unit.y + unit.h : Infinity;
  // The ARROW needs a rate as well: a caption that says "CAGR n/a" stays (it tells the reader why), but an arrow over it claims
  // growth the caption denies, and on a mekko of zeros its anchors are placeholders. The one n/a that keeps its arrow is a
  // measured positive start that falls to a measured zero: there the arrow really does reach the baseline.
  const hasArrow = rate != null || (vFrom > 0 && vTo === 0);
  const tops = a.columnTop.map((y, c) => ({ x: a.categoryX[c], y: y - fs * 0.4 }));
  // A 100% chart's column heights are shares: the arrow lies level, for a series too, and the rate says what moved.
  const level = a.shareTops ? Math.min(fromEnd.y, toEnd.y) : undefined;
  const [start, tip] = [
    { x: x1, y: level ?? fromEnd.y },
    { x: x2, y: level ?? toEnd.y },
  ];
  const placeOver = (over: readonly SceneNode[], ceiling: number) =>
    arrowEnds(
      underArrow(over, tops, start, tip, fs, ARROW + 1),
      start,
      tip,
      a.categoryWidth[from] / 2,
      wantLift,
      Math.max(overTitle + fs * 1.7, ceiling),
    );
  // Under that title only where everything between the ends is cleared there too: a tall column between them may leave no room.
  const under =
    unitFoot + fs <= Math.min(fromEnd.y, toEnd.y)
      ? placeOver(
          drawn.filter((n) => n !== unit),
          unitFoot + fs * 0.2,
        )
      : undefined;
  const placed = under?.clear ? under : placeOver(drawn, 0);
  // Both ends stay inside the chart with the arrowhead's reach. Where they cannot, a small-multiples panel a few points tall,
  // neither the arrow nor its caption is drawn, like every other piece of chrome that cannot be paid for.
  const [y1, y2] = placed.ends.map((p) => p.y);
  const highest = Math.min(y1, y2);
  const down = Math.max(0, ARROW * 1.8 - highest);
  const fits = Math.max(y1, y2) + down <= cfg.height - ARROW * 1.8;
  return { x1, y1: y1 + down, x2, y2: y2 + down, fits, hasArrow, capText, tNode, short: placed.short };
}

/**
 * How much room over the plot the growth arrow lacks to clear everything between its ends, for `buildChart` to draw the chart
 * once more with it (`Decorations.headroom`): at most a fifth of the chart. Null when no arrow and no caption is drawn at all.
 */
export function arrowShortfall(...of: Parameters<typeof cagrGeometry>): number | null {
  const g = cagrGeometry(...of);
  return g && (g.hasArrow ? Math.min(g.short, of[0].height / 5) : 0);
}

/** The CAGR arrow: a diagonal between two column tops, captioned with the rate. Placed over the `drawn` chart, so it comes last. */
export function cagrArrowNodes(...of: Parameters<typeof cagrGeometry>): SceneNode[] {
  const [cfg, style] = of;
  const nodes: SceneNode[] = [];
  const fs = style.fontSize;
  const geometry = cagrGeometry(...of);
  if (geometry) {
    const { x1, y1, x2, y2, fits, hasArrow, capText, tNode } = geometry;
    const angle = (Math.atan2(y2 - y1, x2 - x1) * 180) / Math.PI;
    if (fits && hasArrow)
      nodes.push(
        { kind: "line", x1, y1, x2, y2, stroke: style.text, strokeWidth: 1.25, name: "cagr-line" },
        { kind: "arrowhead", x: x2, y: y2, angle, size: ARROW, fill: style.text, name: "cagr-head" },
      );
    // The arrow is lifted clear of the column tops and the caption sits above it, so on a frame with no headroom the caption
    // meets the TITLE. Its y is decorative (the arrow's endpoints are the anchored data), so it may be shrunk and dropped where
    // they may not. It is not clamped to the title's bottom: a clamp moves a label whether or not the destination is free.
    // Instead it is fitted to the gap between the title and the arrow, and past the floor dropped while KEEPING the arrow.
    // Measured against the title's INK, not `titleHeight`: the reserved band is taller than the text, and the caption may sit
    // inside it.
    const titleInkRight = tNode ? textWidth(tNode.text, tNode.fontSize, true) : 0;
    // The caption is valign-bottom in a `cf * 1.4` box sitting `cf * 1.6` above
    // the arrow, so its ink top is `min(y1, y2) - cf * 1.25`. Clearing the title
    // means keeping that at or below the title's ink bottom.
    const capFits = (f: number) => Math.min(y1, y2) - f * 1.25 >= titleInkBottom(cfg, style);
    let cf = fs;
    while (cf > MIN_LABEL_FS && !capFits(cf)) cf -= 0.5;
    // The box is 90pt at least, but never narrower than its own text: `resolveLabelCollisions` measures `min(box, text)`, so a
    // caption wider than its box would spill where the pass cannot see it.
    const capW0 = Math.min(cfg.width, Math.max(90, Math.ceil(textWidth(capText, fs, true))));
    const capX0 = Math.max(0, Math.min((x1 + x2) / 2 - capW0 / 2, cfg.width - capW0));
    // A caption sitting entirely to the RIGHT of the title's ink cannot collide
    // with it however tall it is, so it keeps its full size.
    const clearOfTitleX = capX0 + (capW0 - textWidth(capText, fs, true)) / 2 >= titleInkRight;
    if (clearOfTitleX) cf = fs;
    // Drawn only where the arrow fits the frame, with or without the arrow itself (an n/a rate keeps its caption).
    if (fits && (clearOfTitleX || capFits(cf))) {
      // Bounded by the frame and re-centred on the arrow at whatever width it gets.
      const capW = capW0;
      nodes.push({
        kind: "text",
        x: capX0,
        y: Math.max(0, Math.min(y1, y2) - cf * 1.6),
        w: capW,
        h: cf * 1.4,
        text: capText,
        fontSize: cf,
        bold: true,
        color: style.text,
        align: "center",
        valign: "bottom",
        name: "cagr-label",
      });
    }
  }
  return nodes;
}

/** What a difference arrow from `from` to `to` says. */
function differenceText(cfg: ChartConfig, a: LayoutAnchors, from: number, to: number, percent: boolean): string {
  // Resolved against the two ends it measures, not handed the raw `numberFormat`: `formatNumber`'s auto ladder stops at two
  // decimals under 1, so an arrow between columns labelled 0.0040 and 0.0060 would caption itself "+0.01".
  const change = settle(to - from, from);
  const fmt = finerFormat([from, to], change, cfg.numberFormat);
  // Ranks are named and not subtracted: from 1st to 3rd is a fall, whichever sign the step has.
  if (a.ranks) return `${formatNumber(from, fmt)} → ${formatNumber(to, fmt)}`;
  // A PERCENTAGE NEEDS A POSITIVE BASE: `to / from - 1` inverts its sign when `from` is negative (-100 -> -200, a loss
  // doubled, would read "+100%" under an arrow pointing down), and growth from a negative base is no meaningful ratio (`cagr()`
  // returns null there too). So it falls back to the ABSOLUTE difference, true on every base.
  const growth = change / from;
  if (percent && from > 0) return formatPercent(growth, deltaDecimals(growth * 100, 0), true, cfg.numberFormat?.locale);
  return formatNumber(change, { ...fmt, forceSign: true });
}

/**
 * Where the difference arrow stands: ten points right of the mark at `last`, held inside the frame (a sparkline has no margin). A
 * point has its number, or its line's name, written beside it: there the arrow stands past what is level with it, or left of the
 * point where the right has no room before the next one. `written`: the texts of the chart, left to right.
 */
function differenceArrowX(
  cfg: ChartConfig,
  a: LayoutAnchors,
  last: number,
  [top, foot]: [number, number],
  written: readonly Box[],
  labelW: number,
): number {
  const x = Math.min(markEnd(a, last) + 10, cfg.width - 5);
  const reach = 4;
  const level = written.filter((b) => b.y < foot + 1 && b.y + b.h > top - 1);
  const hits = (at: number) => level.some((b) => b.x < at + reach && b.x + b.w > at - reach);
  if (a.pointWidth === undefined || !hits(x)) return x;
  let right = x;
  for (const b of level) if (b.x < right + reach && b.x + b.w > right - reach) right = b.x + b.w + reach;
  const next = a.categoryX[last + 1];
  const end = next === undefined ? cfg.width - 5 : next - a.pointWidth;
  if (right <= end) return right;
  const left = a.categoryX[last] - a.pointWidth / 2 - 10;
  // Its caption then stands left of it too, clear of the name before the line.
  return left - 3 - labelW > a.plot.x && !hits(left) ? left : x;
}

/** The ink of every text of a scene, left to right. */
const writtenBoxes = (drawn: readonly SceneNode[]): Box[] =>
  drawn.flatMap((n) => (n.kind === "text" && n.text.trim() ? [inkBox(n)] : [])).sort((p, q) => p.x - q.x);

/** Where the dashed level of the mark at `col` starts: just right of it, past the number or name written beside a point. */
function levelStart(a: LayoutAnchors, col: number, y: number, written: readonly Box[]): number {
  const at = markEnd(a, col) + 2;
  if (a.pointWidth === undefined) return at;
  const beside = written.find(
    (b) => b.x > a.categoryX[col] && b.x < at + 4 && b.x + b.w > at && b.y < y && b.y + b.h > y,
  );
  return beside ? beside.x + beside.w + 1 : at;
}

/** The size of the difference arrow's head: twice this from tip to back. */
const DIFF_HEAD = 5;

/** The difference arrow: a dashed level line and a vertical arrow between two ends. */
function differenceArrowNodes(
  cfg: ChartConfig,
  style: ChartStyle,
  decor: Decorations,
  a: LayoutAnchors,
  drawn: readonly SceneNode[],
): SceneNode[] {
  const nodes: SceneNode[] = [];
  const fs = style.fontSize;
  // Total (column totals) by default; a level difference arrow when `series` names a series: it compares the cumulative stack
  // level at that series, or that series' own values where there is no value axis.
  const diffPair = decor.difference ? clampPair(decor.difference, a) : null;
  /** A value-line anchor gives the arrow a second END without a second category. */
  const spansValueLine =
    decor.difference?.fromValueLine != null &&
    !!a.valueToY &&
    !!(decor.valueLines ?? (decor.valueLine ? [decor.valueLine] : []))[decor.difference.fromValueLine];
  const diffSi = decor.difference?.series;
  /** Does the layout publish a level for the named series? Else the arrow compares totals. */
  const diffByLevel = diffPair != null && levelOf(a, diffPair.from, diffSi) !== undefined;
  // Both ends must stand on a MEASUREMENT: a blank end would be drawn at the baseline and print as a measured zero ("-100%"
  // for `[50, 60, null]`). An arrow anchored at a value line checks only its category end; its FROM end is the line, a number
  // the author typed or the mean of what was measured.
  const diffMeasured =
    diffPair != null &&
    (spansValueLine || levelEndMeasured(cfg, a, diffPair.from, diffSi)) &&
    levelEndMeasured(cfg, a, diffPair.to, diffSi);
  const apart = diffPair != null && (anchorsDiffer(a, diffPair.from, diffPair.to) || spansValueLine);
  if (decor.difference && diffPair && diffMeasured && apart) {
    const { from, to, last } = diffPair;
    // The pixel anchor and the number the arrow prints must describe the same mark, so both come from `columnValue` wherever
    // the layout publishes a value→y map. `columnTop` is the drawn top and can differ: a multi-series LINE chart publishes the
    // topmost point as `columnTop` and the FIRST series' value as `columnValue`, and a STACKED column with a negative segment
    // puts `columnTop` at the positive total and `columnValue` at the net. Where the two agree this is an identity.
    const anchorY = (c: number) => (a.valueToY ? a.valueToY(a.columnValue[c]) : a.columnTop[c]);
    const own = ownValuesOf(cfg, a, diffSi);
    let vFrom = diffByLevel ? levelOf(a, from, diffSi)! : (own?.[from] ?? a.columnValue[from]);
    let yFrom = diffByLevel ? a.valueToY!(vFrom) : anchorY(from);
    const vTo = diffByLevel ? levelOf(a, to, diffSi)! : (own?.[to] ?? a.columnValue[to]);
    const yTo = diffByLevel ? a.valueToY!(vTo) : anchorY(to);
    // Anchor the arrow's start at a value line instead of a column.
    const vlIdx = decor.difference.fromValueLine;
    const vls = decor.valueLines ?? (decor.valueLine ? [decor.valueLine] : []);
    if (vlIdx != null && vls[vlIdx] && a.valueToY) {
      const vl = vls[vlIdx];
      // The same basis the value line is drawn on (`meanOfMeasured`). With no mean line drawn (nothing measured) the arrow stays
      // on its column.
      const level = vl.mode === "mean" ? meanOfMeasured(a) : vl.value;
      if (level != null && hasPlaceOnAxis(cfg, level) && inPlot(a, a.valueToY(level))) {
        vFrom = level;
        yFrom = a.valueToY(vFrom);
      }
    }
    const label = differenceText(cfg, a, vFrom, vTo, decor.difference.percent ?? true);
    const labelW = textWidth(label, fs, true) * BOLD_INK + 2;
    const written = writtenBoxes(drawn);
    // The caption flips to the arrow's other side where its right has no room.
    // From top to foot with its head, which is longer than a small change.
    const tail = yTo + (yTo < yFrom ? 2 : -2) * DIFF_HEAD;
    const x = differenceArrowX(cfg, a, last, [Math.min(yFrom, yTo, tail), Math.max(yFrom, yTo, tail)], written, labelW);
    // Mekko columns share one top and publish no `valueToY`, so both ends of the arrow are on one y: the zero-length
    // geometry is left out and the caption, which reads the columns' own totals, stands alone beside the later column.
    // A 100% chart's tops are shares, which the caption's numbers are not: nothing is drawn between them either.
    const measurable = !!a.valueToY || (yFrom !== yTo && !a.shareTops);
    const level = (name: string, col: number, y: number): SceneNode => ({
      kind: "line",
      // Held inside the frame like `x`: with the arrow clamped back to the edge, the level of a column to its RIGHT would start
      // past the chart and run backwards.
      x1: Math.min(levelStart(a, col, y, written), x + 4),
      y1: y,
      x2: x + 4,
      y2: y,
      stroke: style.mutedText,
      strokeWidth: 0.75,
      dash: [2, 2],
      name,
    });
    if (measurable) {
      nodes.push(level("diff-level", from, yFrom));
      // The arrow stands beside the LATER column; pointing back at an earlier one ({from: 3, to: 0}) the tip gets a level line of
      // its own, running to the column it points at.
      if (from > to) nodes.push(level("diff-level-to", to, yTo));
      nodes.push({
        kind: "line",
        x1: x,
        y1: yFrom,
        x2: x,
        y2: yTo,
        stroke: style.text,
        strokeWidth: 1.25,
        name: "diff-line",
      });
      // Between two equal values there is no way to point.
      if (yTo !== yFrom)
        nodes.push({
          kind: "arrowhead",
          x,
          y: yTo,
          angle: yTo < yFrom ? -90 : 90,
          size: DIFF_HEAD,
          fill: style.text,
          name: "diff-head",
        });
    }
    // The label reads to the RIGHT of the arrow, in a margin only the cartesian frame reserves; a line chart's last category sits
    // against the plot edge, so the caption flips to the arrow's other side where the right has no room.
    const flip = x + 3 + labelW > cfg.width;
    // With no arrow the caption is the later column's own: over it, not beside it where the next column stands.
    const alone = !measurable;
    const capX = alone
      ? Math.max(0, Math.min(cfg.width - labelW, a.categoryX[last] - labelW / 2))
      : flip
        ? Math.max(0, x - 3 - labelW)
        : x + 3;
    nodes.push({
      kind: "text",
      x: capX,
      y: (yFrom + yTo) / 2 - fs * 0.75,
      w: alone || flip ? labelW : Math.max(30, cfg.width - x - 3),
      h: fs * 1.5,
      text: label,
      fontSize: fs,
      bold: true,
      color: style.text,
      align: "left",
      valign: "middle",
      name: "diff-label",
    });
  }
  return nodes;
}

/** Does this height stand in the plot? A bump chart's ranks do not widen for a line past them, which is then not drawn. */
const inPlot = (a: LayoutAnchors, y: number): boolean => y >= a.plot.y - 0.5 && y <= a.plot.y + a.plot.h + 0.5;

/** Dashed horizontals at fixed values, or at the mean of what was measured. */
function valueLineNodes(cfg: ChartConfig, style: ChartStyle, decor: Decorations, a: LayoutAnchors): SceneNode[] {
  const nodes: SceneNode[] = [];
  const fs = style.fontSize;
  // The mean of what was MEASURED (`meanOfMeasured`); with nothing measured there is none to draw.
  const mean = meanOfMeasured(a);
  const valueLines = (decor.valueLines ?? (decor.valueLine ? [decor.valueLine] : [])).filter((vl) =>
    vl.mode === "mean" ? mean != null && hasPlaceOnAxis(cfg, mean) : hasPlaceOnAxis(cfg, vl.value),
  );
  if (valueLines.length && a.valueToY) {
    const values = valueLines.map((vl) => (vl.mode === "mean" ? mean! : vl.value));
    const heights = values.map((v) => a.valueToY!(v));
    // Is another line, or the foot of the plot, less than a number's height away on that side?
    const near = (gap: number) => gap > 0.5 && gap < fs * 1.2;
    const titleFoot = titleInkBottom(cfg, style);
    const roomOver = (h: number) => h - fs * 1.29 >= titleFoot;
    // Where the next number that stands on its own line begins: side by side, so none covers another.
    let across = a.plot.x + 2;
    valueLines.forEach((vl, i) => {
      const value = values[i];
      const y = heights[i];
      if (!inPlot(a, y)) return;
      // Its number would stand on the line over it and read as that line's: it goes under its own, where there is room.
      const lineOver = heights.some((h) => near(y - h));
      const lineUnder = heights.some((h) => near(h - y));
      const crowdedAbove = lineOver && !lineUnder && !near(a.plot.y + a.plot.h - y);
      // With a line on both sides there is room on neither: it stands ON its own line (`settleValueLineLabels` gives it a plate).
      // So have two at the top of the chart, where neither number can stand over the upper one.
      const atTop = lineOver ? heights.some((h) => near(y - h) && !roomOver(h)) : lineUnder && !roomOver(y);
      const onLine = (lineOver && lineUnder) || atTop;
      // The chart's own precision, not `formatNumber`'s per-value fallback (see `finerFormat`): a mean of 0.005 over bars labelled
      // 0.0040 / 0.0050 / 0.0060 must not read "Ø 0.01".
      const vlFmt = finerFormat(a.columnValue, value, cfg.numberFormat, vl.mode === "value");
      // ABOVE THE LINE, unless that is off the chart or onto the title: the label's ink reaches `fs * 1.29` over the line, so a
      // line at the top of the axis leaves too little. Below the line it keeps the room, as every label hung over a mark does.
      const above = !crowdedAbove && roomOver(y);
      // A number on its own line that would leave the top of the chart is not said; the line stays.
      const text = onLine && y < fs * 0.7 ? "" : (vl.mode === "mean" ? "Ø " : "") + formatNumber(value, vlFmt);
      const x = onLine ? across : a.plot.x + 2;
      if (onLine && text) across += textWidth(text, fs * 0.95) + fs;
      nodes.push(
        {
          kind: "line",
          x1: a.plot.x,
          y1: y,
          x2: a.plot.x + a.plot.w,
          y2: y,
          stroke: style.mutedText,
          strokeWidth: 1,
          dash: [3, 2],
          name: `value-line-${i}`,
        },
        {
          kind: "text",
          x,
          y: onLine ? y - fs * 0.7 : above ? y - fs * 1.5 : y + fs * 0.1,
          w: 100,
          h: fs * 1.4,
          text,
          fontSize: fs * 0.95,
          color: style.mutedText,
          align: "left",
          valign: onLine ? "middle" : above ? "bottom" : "top",
          name: `value-line-label-${i}`,
        },
      );
    });
  }
  return nodes;
}

/** Speech-bubble callouts: a comment anchored to a column or level. */
export function calloutNodes(cfg: ChartConfig, style: ChartStyle, decor: Decorations, a: LayoutAnchors): SceneNode[] {
  const nodes: SceneNode[] = [];
  const fs = style.fontSize;
  decor.callouts?.forEach((co, i) => {
    const c = categoryAt(co.category, a.categoryX.length);
    // A callout about no category has nowhere to stand (every coordinate would be NaN), and one without words says nothing.
    if (c == null || !co.text) return;
    const mark = a.markAt?.[c];
    // A kind that says where its marks are, and has none for this category (a blank or a zero): there is nothing to point at.
    if (a.markAt && !mark) return;
    // A clustered bar stands beside its neighbours: the bubble points at the bar it names, or at the tallest one, and never
    // at the middle of the cluster. Layouts that publish no such place anchor on the category's centre.
    const lv = levelOf(a, c, co.series);
    const namedBar = lv !== undefined && Number.isFinite(lv) ? a.seriesX?.[c]?.[co.series!] : a.columnTopX?.[c];
    const ax = mark?.x ?? (Number.isFinite(namedBar) ? namedBar! : a.categoryX[c]);
    // A callout is a comment, not a claim: a series with no mark here (NaN, a line on its own axis) keeps its text and points
    // at the column, where a level ARROW is withheld.
    const ay = mark?.y ?? (lv !== undefined && Number.isFinite(lv) ? a.valueToY!(lv) : a.columnTop[c]);
    // FITTED TO THE CHART in width and in the height under the title, then dropped: a callout is a sentence somebody typed and nothing else bounds it. The clamp below
    // centres a box that cannot fit between its bounds, so an oversized bubble would hang off both edges, and a box is not
    // clipped. Shrink-then-drop as every label; below `MIN_LABEL_FS` it is not drawn at all.
    let cf = fs;
    const over = () =>
      textWidth(co.text, cf) + cf * 1.2 > cfg.width || titleInkBottom(cfg, style) + cf * 1.9 > cfg.height;
    while (cf > MIN_LABEL_FS && over()) cf -= 0.5;
    if (over()) return;
    const w = textWidth(co.text, cf) + cf * 1.2;
    const h = cf * 1.9;
    // The bubble hovers above the anchor, but a 100% or mekko chart has no `valueToY`, so every callout anchors on
    // `columnTop`, the plot ceiling, and so does one naming the tallest column. Keep the bubble on the canvas: one overlapping
    // its column still reads.
    const clamp = (v: number, lo: number, hi: number) => (lo > hi ? (lo + hi) / 2 : Math.min(hi, Math.max(lo, v)));
    const bx = clamp(ax + (co.dx ?? 0), w / 2, cfg.width - w / 2);
    // The ceiling is the TITLE's ink, not the top of the canvas, or the bubble lands on the chart's name on the kinds with no
    // `valueToY`. A bubble pushed down still has a tail to its anchor; where the frame cannot hold it under the title the
    // clamp's `lo > hi` arm centres it.
    const by = clamp(ay - cf * 4.2 + (co.dy ?? 0), titleInkBottom(cfg, style) + h / 2, cfg.height - h / 2);
    nodes.push(
      {
        kind: "line",
        x1: bx,
        y1: by + h / 2 - 1,
        x2: ax,
        y2: ay - 2,
        stroke: style.text,
        strokeWidth: 0.75,
        name: `callout-tail-${i}`,
      },
      {
        kind: "rect",
        x: bx - w / 2,
        y: by - h / 2,
        w,
        h,
        fill: style.background,
        stroke: style.text,
        strokeWidth: 1,
        name: `callout-box-${i}`,
      },
      {
        kind: "text",
        x: bx - w / 2,
        y: by - h / 2,
        w,
        h,
        text: co.text,
        fontSize: cf,
        color: style.text,
        align: "center",
        valign: "middle",
        name: `callout-text-${i}`,
      },
    );
  });
  return nodes;
}

/**
 * think-cell's signature annotations but the callouts (`calloutNodes`), computed from layout anchors so they
 * work identically across chart types.
 */
export function decorationNodes(
  cfg: ChartConfig,
  style: ChartStyle,
  decor: Decorations,
  a: LayoutAnchors,
  drawn: readonly SceneNode[],
): SceneNode[] {
  // Every decoration anchors to the category geometry; a chart that drew no segments (a single-0 pie) has empty anchor arrays,
  // so there is nothing to annotate.
  if (!a.categoryX.length) return [];
  return [...differenceArrowNodes(cfg, style, decor, a, drawn), ...valueLineNodes(cfg, style, decor, a)];
}

/**
 * Where category `c` ends on the side of the one before (-1) or after it (1): midway between the two marks' edges, whatever a layout's
 * `categoryWidth` measures (a bar, a whole slot, a mekko's column, a violin's spread). The first and last reach as far out as in;
 * a lone category has no neighbour to end at (undefined).
 */
function categoryEdge(a: LayoutAnchors, c: number, side: -1 | 1): number | undefined {
  const { categoryX: x, categoryWidth: w } = a;
  const towards = (n: number) => {
    const out = Math.sign(x[n] - x[c]);
    return (x[c] + (out * w[c]) / 2 + x[n] - (out * w[n]) / 2) / 2;
  };
  if (x[c + side] !== undefined) return towards(c + side);
  return x[c - side] === undefined ? undefined : 2 * x[c] - towards(c - side);
}

/** How far category `c` reaches from its one end to the other (`categoryEdge`); no limit where it is alone. */
export function categorySpan(a: LayoutAnchors, c: number): number {
  const [lo, hi] = [categoryEdge(a, c, -1), categoryEdge(a, c, 1)];
  return lo === undefined || hi === undefined ? Infinity : Math.abs(hi - lo);
}

/** The far side of the mark at category `c`: a column's edge, or a point's. */
const markEnd = (a: LayoutAnchors, c: number): number => a.categoryX[c] + (a.pointWidth ?? a.categoryWidth[c]) / 2;

/**
 * Shaded background bands highlighting an axis region — drawn BEHIND the
 * data (the caller prepends these to the scene). axis "y" spans a value
 * range; axis "x" spans category indices.
 */
export function bandNodes(cfg: ChartConfig, style: ChartStyle, decor: Decorations, a: LayoutAnchors): SceneNode[] {
  const nodes: SceneNode[] = [];
  // Every stripe first and then every name: a later stripe would paint over an earlier name.
  const names: SceneNode[] = [];
  const fs = style.fontSize;
  decor.bands?.forEach((band, i) => {
    // A dark canvas gets the mirrored tint, as scatter bands do.
    const fill = band.color ?? zoneFill(style.background, "#f2f1ec");
    let r: { x: number; y: number; w: number; h: number } | null = null;
    // `axis` names the DATA axis the band spans, not a screen direction: "y" is a range of VALUES and "x" a range of
    // CATEGORIES, whichever way the chart is turned.
    const H = !!cfg.horizontal;
    const valueToPos = H ? a.valueToX : a.valueToY;
    if (band.axis === "y" && valueToPos) {
      // Clip to the plot: band.from/to may fall outside the value domain and the map extrapolates; a band entirely outside
      // collapses to w/h <= 0 and is dropped.
      const v1 = valueToPos(band.from);
      const v2 = valueToPos(band.to);
      if (H) {
        const left = Math.max(a.plot.x, Math.min(v1, v2));
        const right = Math.min(a.plot.x + a.plot.w, Math.max(v1, v2));
        r = { x: left, y: a.plot.y, w: right - left, h: a.plot.h };
      } else {
        const top = Math.max(a.plot.y, Math.min(v1, v2));
        const bot = Math.min(a.plot.y + a.plot.h, Math.max(v1, v2));
        r = { x: a.plot.x, y: top, w: a.plot.w, h: bot - top };
      }
    } else if (band.axis === "x" && a.categoryX.length) {
      const from = categoryAt(band.from, a.categoryX.length);
      const to = categoryAt(band.to, a.categoryX.length);
      if (from == null || to == null) return;
      const c1 = Math.min(from, to);
      const c2 = Math.max(from, to);
      // Mekko columns of nothing have no width to shade, only the gaps beside them.
      if (a.categoryWidth.slice(c1, c2 + 1).every((w) => w <= 0)) return;
      // Clipped to the plot, as the value-range branch is.
      const lo = H ? a.plot.y : a.plot.x;
      const hi = lo + (H ? a.plot.h : a.plot.w);
      const e1 = categoryEdge(a, c1, -1) ?? lo;
      const e2 = categoryEdge(a, c2, 1) ?? hi;
      const m1 = Math.max(lo, Math.min(e1, e2));
      const m2 = Math.min(hi, Math.max(e1, e2));
      r = H ? { x: a.plot.x, y: m1, w: a.plot.w, h: m2 - m1 } : { x: m1, y: a.plot.y, w: m2 - m1, h: a.plot.h };
    }
    if (!r || r.w <= 0 || r.h <= 0) return;
    nodes.push({ kind: "rect", ...r, fill, name: `band-${i}` });
    if (band.label) {
      // FITTED TO THE CHART, not to the band, and dropped when even that cannot be met. `fitPlot` grows a squeezed plot UP from
      // its bottom edge, so on a cramped chart the band can start near the foot of the frame and its label would be drawn below
      // it. Bounded by the frame rather than the band deliberately: a band can be a sliver, and fitting the label to it would drop
      // the name of every thin band; ink outside the frame is drawn on the slide.
      const room = cfg.width - (r.x + 3);
      const below = cfg.height - (r.y + 1);
      let bf = Math.min(fs * 0.9, below / 1.3);
      while (bf > MIN_LABEL_FS && textWidth(band.label, bf) > room) bf -= 0.5;
      if (bf >= MIN_LABEL_FS && room > 0 && textWidth(band.label, bf) <= room) {
        names.push({
          kind: "text",
          x: r.x + 3,
          y: r.y + 1,
          // No narrower than the name, which may run past a thin band: every pass measures it by this box.
          w: Math.max(20, r.w - 6, textWidth(band.label, bf)),
          h: bf * (1.3 / 0.9),
          text: band.label,
          fontSize: bf,
          color: bandInk(style, flatOver(fill, style.background)),
          align: "left",
          valign: "top",
          name: `band-label-${i}`,
        });
      }
    }
  });
  pushAll(nodes, names);
  return nodes;
}

/**
 * The two categories an arrow names, as the author wrote them (`from`, `to`) and left to right (`first`, `last`). The
 * DIRECTION belongs to the value and the arrow head, so they take `from`/`to`; only the geometry (where the arrow stands and
 * how far a level line reaches) takes `first`/`last`.
 */
function clampPair(
  p: { from: number; to: number },
  a: LayoutAnchors,
): { from: number; to: number; first: number; last: number } | null {
  const n = a.categoryX.length;
  const from = categoryAt(p.from, n);
  const to = categoryAt(p.to, n);
  if (from == null || to == null) return null;
  return { from, to, first: Math.min(from, to), last: Math.max(from, to) };
}

/**
 * The ink for a band's own name: the muted text colour while that reads on the
 * band's fill (3:1), else the main text colour, else whichever of black or
 * white the fill calls for. On a dark canvas the mirrored band tint is a mid
 * grey the muted ink only just clears.
 */
export function bandInk(style: ChartStyle, fill: string): string {
  for (const c of [style.mutedText, style.text]) if (contrastRatio(c, fill) >= 3) return c;
  return contrastInk(fill, style.background);
}
