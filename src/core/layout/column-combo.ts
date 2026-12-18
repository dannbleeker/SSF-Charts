/**
 * Combo chart: a column (or waterfall, mekko, area) base with line and marker
 * series drawn over it. Split out of `column.ts`, which still exports
 * `layoutCombo`.
 */
import type { ChartConfig, ChartStyle, Decorations, NumberFormat } from "../types";
import { textWidth, type TextNode } from "../scene";
import { clipToWidth } from "../elements";
import { formatNumber, niceTicks, resolveAxisFormat, resolveFormat } from "../format";
import { seriesColor } from "../style";
import {
  printsOnTitle,
  titleInkBottom,
  aboveMarkFontSize,
  CLIP_SLACK,
  labelBesidePoint,
  pointLabelText,
  bandFontSize,
  tickGapScale,
  markInFrame,
  MIN_LABEL_FS,
  type Frame,
} from "./frame";
import { layoutWaterfall, detailParents } from "./waterfall";
import { layoutMekko } from "./mekko";
import { layoutLine } from "./line";
import { maxOf, minOf } from "../agg";
import { tightBox } from "../collide";
import { layoutColumns, type LayoutResult } from "./column";
import {
  applyGutterSpread,
  horizontalNameY,
  legendNamesItAndSomethingIsInTheWay,
  ownNamePlacer,
  uprightNameY,
} from "./combo-names";
import type { GutterName } from "./column-names";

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
 * The one shift that brings a sideways secondary strip onto the canvas, `ats` being
 * where its labels are centred and `half` half of each box (`boxW` wide).
 *
 * Moved as a block from the extent of its BOXES, which are `fs * 3.4` wide — wider
 * than most of the numbers in them — so a box that hangs off an end does not mean
 * the ink does, and the box rule has always been the one that decided. Where it
 * leaves a label's INK off the canvas the frame clip cuts the number, "-10…" for
 * -100: a strip that began 2pt inside the canvas and ran 7pt off the right was moved
 * left by the overhang, and its first label's ink went off the left instead. The
 * shift the boxes asked for stands wherever it keeps every label whole, so no strip
 * that was fine moves; otherwise it is the smallest that does, and NaN when the ink
 * of the whole strip is wider than the canvas — dropped rather than crushed, the
 * answer this strip already gives when it will not fit.
 */
function sidewaysStripShift(ats: number[], inks: number[], boxW: number, half: number, canvasW: number): number {
  // The boxes' rule, as it always was: each is `boxW` wide, centred on its tick.
  const lefts = ats.map((q) => q - half);
  const under = Math.min(...lefts);
  const over = Math.max(...lefts) + boxW - canvasW;
  if (under < 0 && over > 0) return NaN; // wider than the canvas — see below
  const shift = under < 0 ? -under : over > 0 ? -over : 0;
  // And the ink's, which is what the clip reads.
  const on = (s: number) =>
    ats.every((q, i) => q + s - inks[i] / 2 >= -CLIP_SLACK && q + s + inks[i] / 2 <= canvasW + CLIP_SLACK);
  if (on(shift)) return shift;
  const lo = Math.min(...ats.map((q, i) => q - inks[i] / 2));
  const hi = Math.max(...ats.map((q, i) => q + inks[i] / 2));
  if (hi - lo > canvasW) return NaN;
  return lo < 0 ? -lo : hi > canvasW ? canvasW - hi : 0;
}

/**
 * The width the plot gives up so the upright SECONDARY value axis has a gutter of its
 * own — or 0 while its labels are not cut, which is every chart whose numbers fit.
 *
 * The strip reserves no gutter: the plot runs to the canvas edge and the strip
 * overlaps its last few points rather than draw off the chart, and its box is
 * `fs * 3.4` pinned at the canvas's edge, whatever the numbers in it are. A label of
 * eight figures is 49pt, so the frame clip made "20,00…" of 20,000,000. Reserving a
 * gutter for every dual-axis chart was refused (it shrinks the roomy ones that have
 * no collision to fix), so it is reserved only where the labels would be cut, and
 * only by what they need: the plot's right edge moves in until the strip, widened to
 * its widest label, stands in the room that frees — clear of the bars, not over them
 * in grey on blue. Capped at a share of the chart, beyond which `secondaryStrip`
 * shrinks what is left.
 *
 * Asked of the plot the base chart laid out, so the caller lays it out again at the
 * narrower width: the margins beside the plot (series names, a difference arrow's
 * room) are the base's, and nothing here knows them.
 */
function secondaryStripRoom(
  lineMin: number,
  lineMax: number,
  fmt: Partial<NumberFormat> | undefined,
  fs: number,
  plot: Frame,
  canvasW: number,
): number {
  const ticks = niceTicks(Math.min(0, lineMin), lineMax, 5);
  const axisFmt = resolveAxisFormat(ticks, fmt);
  const min = ticks[0];
  const max = ticks[ticks.length - 1];
  const toY = (v: number) => plot.y + plot.h - ((v - min) / (max - min || 1)) * plot.h;
  // The size the labels will be drawn at, the one `layoutCombo` fits them to.
  const scale = tickGapScale(fs * 0.9, ticks, toY, plot.h, () => fs * 1.4);
  const ink = Math.max(0, ...ticks.map((t) => textWidth(formatNumber(t, axisFmt), fs * 0.9 * scale)));
  const right = plot.x + plot.w;
  // Where the strip starts today, and whether its widest label is cut there.
  if (scale <= 0 || Math.max(0, Math.min(right + 2, canvasW - fs * 3.4 * scale)) + ink <= canvasW + CLIP_SLACK)
    return 0;
  return Math.min(right + ink + 4 - canvasW, canvasW * 0.4);
}

/**
 * The box and the size of the SECONDARY value axis's tick labels, given the size
 * its ticks' spacing allows (`gapScale`, as `tickGapScale` answers it).
 *
 * The strip's box was `fs * 3.4`, pinned at the canvas's edge, whatever the numbers
 * in it were, so a label of eight figures (49pt) was cut by the frame clip into
 * "20,00…". Where `secondaryStripRoom` could not give it a gutter of its own — it is
 * capped — this is what is left.
 *
 * Upright, where the box is left-aligned from the plot's right edge (or from
 * `canvasW - boxW`, whichever is further left), the box widens to the label and the
 * strip slides left over the plot by the difference, which is the trade this strip
 * has always made. A label the existing box holds keeps it, to the last bit. A
 * label that would need more than a share of the chart shrinks to that share, and a
 * strip that would then be below the floor returns `scale: 0` — dropped, the answer
 * this strip gives when its ticks will not fit. Never a number cut in half.
 *
 * Sideways the labels are CENTRED on their ticks and the boxes stay as they were: a
 * centred label is not cut by a box narrower than itself, only by the canvas. The
 * caller moves the strip onto the canvas as a block and checks it with `inks` — each
 * label's width at the size it is drawn at (`sidewaysStripShift`).
 */
function secondaryStrip(
  texts: string[],
  fs: number,
  gapScale: number,
  sideways: boolean,
  plotRight: number,
  canvasW: number,
): { boxW: number; scale: number; inks: number[] } {
  const boxW = fs * 3.4 * gapScale;
  const inksAt = (scale: number) => texts.map((t) => textWidth(t, fs * 0.9 * scale));
  const inks = inksAt(gapScale);
  if (gapScale <= 0 || sideways) return { boxW, scale: gapScale, inks };
  const ink = Math.max(0, ...inks);
  const left = (w: number) => Math.max(0, Math.min(plotRight + 2, canvasW - w));
  if (left(boxW) + ink <= canvasW + CLIP_SLACK) return { boxW, scale: gapScale, inks };
  const cap = canvasW * 0.4;
  if (ink + 2 <= cap) return { boxW: Math.max(boxW, Math.ceil(ink) + 2), scale: gapScale, inks };
  const scale = (gapScale * (cap - 2)) / ink;
  return fs * 0.9 * scale >= MIN_LABEL_FS ? { boxW: cap, scale, inks: inksAt(scale) } : { boxW, scale: 0, inks };
}

/**
 * Combo chart, think-cell style: stacked columns plus line series drawn over
 * them on the same value axis. Series with `type: "line"` become lines; if
 * none is marked, the last series does.
 */
export function layoutCombo(cfg: ChartConfig, style: ChartStyle, decor: Decorations): LayoutResult {
  /** Drawn over the columns rather than as one: a line, or bare markers. */
  const isOverlay = (s: (typeof cfg.data.series)[number]) => s.type === "line" || s.type === "marker";
  const marked = cfg.data.series.some(isOverlay);
  const nSeries = cfg.data.series.length;
  // Unmarked combo: the last series is the line, the rest are columns. A lone
  // series is a plain column, not both a column *and* a line (which would
  // double-render it).
  const lines = marked ? cfg.data.series.filter(isOverlay) : nSeries > 1 ? cfg.data.series.slice(-1) : [];
  const cols = marked
    ? cfg.data.series.filter((s) => !isOverlay(s))
    : nSeries > 1
      ? cfg.data.series.slice(0, nSeries - 1)
      : cfg.data.series;

  // Column mode: stacked (default), clustered, 100%, waterfall, or mekko.
  const columnsKind = cfg.combo?.columns ?? "stacked";
  // Independent axes: each line series gets its own scale (labelled, no shared
  // secondary-axis ticks) — for dashboards mixing unlike units.
  const independent = cfg.combo?.lineAxes === "independent" && lines.length >= 1;
  // Mekko (% normalised) and 100% columns expose no value→y map, so a line
  // needs its own axis; waterfall and column bases carry a shared scale.
  const noPrimaryAxis = columnsKind === "stacked100" || columnsKind === "mekko";
  // One shared scale: whichever of column extent / line values reaches higher.
  const stackMax =
    columnsKind === "clustered"
      ? maxOf(
          cols.flatMap((s) => s.values.filter((v): v is number => v != null)),
          0,
        )
      : maxOf(
          cfg.data.categories.map((_, c) => cols.reduce((a, s) => a + Math.max(0, s.values[c] ?? 0), 0)),
          0,
        );
  const lineMax = maxOf(
    lines.flatMap((s) => s.values.filter((v): v is number => v != null)),
    0,
  );
  // A shared-axis line can also dip BELOW the column base — e.g. a negative
  // overlay over all-positive or all-zero bars. The column scale floors at its
  // own data only, so without this the line plots far off the bottom of the plot
  // (a fuzz-found overshoot). Mirror the max-overflow fix: drop the shared floor
  // to the line, but only when it actually reaches lower than the columns would,
  // so combos whose bars already run more negative are left untouched.
  const lineMin = minOf(
    lines.flatMap((s) => s.values.filter((v): v is number => v != null)),
    0,
  );
  const colMin =
    columnsKind === "clustered"
      ? minOf(
          cols.flatMap((s) => s.values.filter((v): v is number => v != null)),
          0,
        )
      : minOf(
          cfg.data.categories.map((_, c) => cols.reduce((a, s) => a + Math.min(0, s.values[c] ?? 0), 0)),
          0,
        );
  //
  // NO FLOOR OF 1 on any of the shared/secondary ranges below. `stackMax` and
  // `lineMax` are seeded at 0 already and `niceTicks(0, 0)` answers [0, 1], so an
  // all-zero combo has its guard; a `1` on top forced every combo whose data is
  // BELOW 1 onto a 0..1 axis: a 0.2 segment under a line topping out at 0.6 drew 55pt
  // tall where the same numbers x100 drew 91pt, and a secondary strip read 0.0 / 0.5 /
  // 1.0 against 0 / 40 / 60. The unit set the picture. butterfly, radar and cascade
  // lost the same floor in 47aa582.
  const sharedFloor = lineMin < colMin ? niceTicks(lineMin, Math.max(stackMax, lineMax))[0] : undefined;
  // Waterfall columns reach their running cumulative total, not the per-category
  // positive sum, so `stackMax` understates them; track the cumulative peak so a
  // shared-axis line taller than it isn't clipped off the top of the plot.
  const wf = (() => {
    const totals = new Set(cfg.waterfall?.totalIndices ?? []);
    const spacers = new Set(cfg.waterfall?.spacerIndices ?? []);
    const detailOf = detailParents(cfg);
    let running = 0;
    let max = 0;
    let min = 0;
    cfg.data.categories.forEach((_, c) => {
      // Match waterfallChain exactly: totals redraw the running level (no advance),
      // spacers carry it across unchanged, and detail-group columns decompose their
      // parent IN PLACE — none advance the chain. Counting spacer/detail columns
      // here overstated the peak, so the line-overflow stretch never fired and a
      // taller shared-axis line clipped off the top. Every column series
      // contributes to a real step (layoutWaterfall stacks them all).
      if (!totals.has(c) && !spacers.has(c) && !detailOf.has(c)) {
        running += cols.reduce((a, s) => a + (s.values[c] ?? 0), 0);
      }
      max = Math.max(max, running);
      min = Math.min(min, running);
    });
    return { max, min };
  })();
  // Secondary axis: line series get their own right-hand scale. A 100% / mekko
  // base forces it. Independent axes replace the shared secondary axis.
  const secondary = (!!cfg.secondaryAxis || noPrimaryAxis) && !independent;
  // A shared-axis line that overflows the waterfall's cumulative peak needs the
  // column scale stretched to fit it (only then — otherwise leave the
  // waterfall's own auto scale untouched to preserve existing layouts).
  const waterfallLineOverflow =
    columnsKind === "waterfall" && !secondary && !independent && cfg.scale?.max == null && lineMax > wf.max;
  // The mirror case #157 missed: a shared-axis line dipping BELOW the waterfall's
  // running trough (or below 0) needs the floor stretched down, or its low points
  // plot off the bottom of the plot.
  const waterfallLineUnderflow =
    columnsKind === "waterfall" && !secondary && !independent && cfg.scale?.min == null && lineMin < wf.min;
  // Overflow keeps its exact prior form (snapshot-neutral); underflow only adds a
  // min. When both fire, one niceTicks over the combined range keeps ticks aligned.
  // None of the three takes a floor of 1 any more (see `sharedFloor`): each only
  // fires with a line that actually reaches past the waterfall, so the range is
  // never empty, and a line below 1 is stretched to its own top, not to 1.
  const wfScale =
    waterfallLineOverflow && waterfallLineUnderflow
      ? (() => {
          const t = niceTicks(Math.min(lineMin, wf.min), Math.max(lineMax, wf.max));
          return { ...cfg.scale, min: t[0], max: t[t.length - 1] };
        })()
      : waterfallLineOverflow
        ? { ...cfg.scale, max: niceTicks(0, Math.max(lineMax, wf.max)).pop() }
        : waterfallLineUnderflow
          ? { ...cfg.scale, min: niceTicks(Math.min(lineMin, wf.min), Math.max(lineMax, wf.max))[0] }
          : cfg.scale;
  const colCfg: ChartConfig = {
    ...cfg,
    kind: columnsKind,
    data: { ...cfg.data, series: cols },
    scale:
      columnsKind === "stacked100"
        ? undefined
        : columnsKind === "mekko"
          ? cfg.scale
          : columnsKind === "waterfall"
            ? wfScale
            : cfg.scale?.max != null || secondary
              ? cfg.scale
              : {
                  ...cfg.scale,
                  min: cfg.scale?.min ?? sharedFloor,
                  max: niceTicks(0, Math.max(stackMax, lineMax)).pop(),
                },
  };
  /**
   * The lines, declared to the legend the column layout is about to draw.
   *
   * `colCfg` has them removed — they are drawn here, afterwards — and the legend
   * is built from `colCfg`, so a combo's legend named its columns and never its
   * lines. At every size, not only crowded ones. Where the line's own end-of-line
   * name also could not be drawn (a 120x90 horizontal combo at 6pt), the series
   * had no name anywhere on the chart.
   *
   * Coloured the way the line itself is: `seriesColor(style, cols.length + li)`
   * is exactly what the overlay below paints with, so the chip is a miniature of
   * the line rather than a second opinion about it.
   */
  const decorWithLines: Decorations = {
    ...decor,
    legendAlso: decor.seriesLabels
      ? lines.map((s, li) => ({
          label: s.scenario ? `${s.name} (${s.scenario})` : s.name,
          color: seriesColor(style, cols.length + li, s.color),
        }))
      : undefined,
  };
  const baseAt = (c: ChartConfig) =>
    columnsKind === "waterfall"
      ? layoutWaterfall(c, style, decorWithLines)
      : columnsKind === "mekko"
        ? layoutMekko(c, style, decorWithLines)
        : columnsKind === "area"
          ? layoutLine(c, style, decorWithLines)
          : layoutColumns(c, style, decorWithLines);
  let result = baseAt(colCfg);
  // An upright secondary axis whose numbers the strip beside the plot cannot hold
  // takes its own gutter from the plot (`secondaryStripRoom`): the base is laid out
  // again, narrower, and the strip stands in what that frees.
  const stripRoom = secondary
    ? secondaryStripRoom(lineMin, lineMax, cfg.numberFormat, style.fontSize, result.anchors.plot, cfg.width)
    : 0;
  if (stripRoom > 0 && !cfg.horizontal) result = baseAt({ ...colCfg, width: cfg.width - stripRoom });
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
  // No value→q map on the base and no line axis at all → nothing to overlay.
  // Read the map that matches the ORIENTATION: `valueToY` is undefined on every
  // horizontal base, which used to drop each overlay series silently, while the
  // chart's accessible description still listed it.
  const baseMap = H ? anchors.valueToX : anchors.valueToY;
  if (!baseMap && !secondary && !independent) return result;

  const fs = style.fontSize;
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
  const rowPitch =
    anchors.categoryX.length > 1 ? Math.abs(anchors.categoryX[1] - anchors.categoryX[0]) : anchors.plot.h;
  const pointFs = H ? bandFontSize(fs, rowPitch, 1.4) : fs;
  /** Value → coordinate along the value axis (x when horizontal, y when not). */
  let lineToY = baseMap ?? ((v: number) => (H ? anchors.plot.x + v : anchors.plot.y + anchors.plot.h - v));
  /** Point for a value at a category, in the base chart's orientation. */
  const pointAt = (q: number, c: number) => (H ? { x: q, y: anchors.categoryX[c] } : { x: anchors.categoryX[c], y: q });
  if (secondary) {
    // Span down to any negative line value, not just up from 0 — anchoring the
    // secondary axis at 0 mapped a negative point below the plot floor. For an
    // all-positive line min(0, lineMin) is 0, so the domain and mapping are
    // unchanged (byte-identical); only a negative overlay is rescued.
    //
    // The top is the line's own maximum (seeded 0, so `niceTicks(0, 0)` = [0, 1]
    // still guards an all-zero line). It was `Math.max(1, lineMax)`, which put a
    // line of fractions on a 0.0 / 0.5 / 1.0 strip — see the shared scale above.
    const ticks2 = niceTicks(Math.min(0, lineMin), lineMax, 5);
    const min2 = ticks2[0];
    const max2 = ticks2[ticks2.length - 1];
    const plot = anchors.plot;
    lineToY = H
      ? (v: number) => plot.x + ((v - min2) / (max2 - min2 || 1)) * plot.w
      : (v: number) => plot.y + plot.h - ((v - min2) / (max2 - min2 || 1)) * plot.h;
    const fmt2 = resolveAxisFormat(ticks2, cfg.numberFormat);
    /**
     * How much of its size this strip may keep, from the gap between its own
     * ticks. Zero drops the numbers and leaves the axis to its gridlines.
     *
     * IT HAD NO FIT AT ALL, which made it the largest single shape left in this
     * project's overlap sweep — 617 pairs of `secondary-axis` on
     * `secondary-axis`, plus 320 more onto the category names it was drawn
     * across. Every combo, pareto and dual-axis column draws this strip, and the
     * scatter a few hundred lines away had the very fit it needed.
     *
     * The two orientations need DIFFERENT dimensions, which is the whole reason
     * `tickGapScale` takes a `want`. Sideways the labels sit at one y and spread
     * along x, so what one needs is its WIDTH; upright they stack down the right
     * edge, so it is a line height. Measuring the wrong one is how a scatter's x
     * axis came to be drawn through itself.
     */
    const gapScale2 = tickGapScale(
      fs * 0.9,
      ticks2,
      lineToY,
      H ? plot.w : plot.h,
      H ? (t) => textWidth(formatNumber(t, fmt2), fs * 0.9) + 2 : () => fs * 1.4,
    );
    /**
     * One shift for the WHOLE sideways strip, rather than a clamp per label.
     *
     * The clamp below keeps a label on the canvas, and sideways that is not a
     * free move: the labels are spaced along x, so pulling the last one left
     * closes the gap the fit above had just opened. A horizontal pareto at 80x60
     * had its ticks fitted to a 19.8pt gap and then squeezed into 14.8, and the
     * numbers touched anyway — the fit was right and the clamp undid it.
     *
     * Moving all of them by the same amount keeps every gap exactly as measured.
     * Where the strip cannot be brought onto the canvas whole — it is wider than
     * the chart — the numbers are dropped rather than crushed, which is the
     * answer this strip already gives when its ticks will not fit.
     *
     * Upright there is nothing to do: every label shares one x, so clamping it
     * moves the strip as a block already.
     */
    /**
     * The box and the size the labels are drawn at once their WIDTH has had its say
     * (`secondaryStrip`): the gap above fits them to each other, and nothing fitted
     * them to the box, which is `fs * 3.4` — 34pt, pinned to the canvas's edge — so
     * an eight-figure tick was cut to "20,00…" by the frame clip.
     */
    const texts2 = ticks2.map((t) => formatNumber(t, fmt2));
    const { boxW, scale: tickScale2, inks } = secondaryStrip(texts2, fs, gapScale2, H, plot.x + plot.w, cfg.width);
    /**
     * THE STRIP YIELDS TO WHATEVER IS ALREADY THERE.
     *
     * No gutter is reserved for it — the note at the push below says so — and
     * that is the whole of this family of collisions. Sideways it sits above the
     * plot at `plot.y - fs * 1.5`, clamped by `Math.max(0, …)`, so a chart whose
     * chrome has squeezed the plot to the ceiling pins the whole strip onto the
     * TITLE. Upright it sits two points right of the plot, where a narrow chart
     * has the category names, the primary value axis, the legend and the series
     * names. 184 pairs across the variant sweep, spread thin over every kind
     * that can carry an overlay.
     *
     * Reserving a gutter was the other option and it is the worse one: it would
     * shrink the plot on every dual-axis chart, including the roomy ones that
     * have no collision to fix.
     *
     * So the secondary strip is the one that gives way. It is the add-on — the
     * base chart's own axis, its category names and its legend were placed
     * first and describe the bars — and this is the same answer its own note
     * already gives for the title: a tick that cannot be labelled inside the
     * chart keeps its gridline and loses its number.
     *
     * Tested against `nodes` as it stands right now, which is exactly the base
     * chart plus the title. Anything drawn AFTER this point is the overlay's
     * own, and those are fitted against each other by the rules above.
     */
    const placedText = nodes.filter((n): n is TextNode => n.kind === "text" && !!String(n.text).trim()).map(tightBox);
    const landsOnSomething = (x: number, y: number, w: number, h: number) =>
      placedText.some((b) => x < b.x + b.w && b.x < x + w && y < b.y + b.h && b.y < y + h);
    const stripShift =
      H && tickScale2 > 0 ? sidewaysStripShift(ticks2.map(lineToY), inks, boxW, fs * 1.7 * tickScale2, cfg.width) : 0;
    for (const t of tickScale2 > 0 && !Number.isNaN(stripShift) ? ticks2 : []) {
      // The base chart's own axis sits below (horizontal) or left (vertical), so
      // the secondary strip goes on the opposite side: above the plot for bars,
      // right of it for columns. Drawn at plot right on a bar chart it ran off
      // the canvas edge. On a bar chart it is also pinned to the canvas top when
      // the chrome left no room — an untitled one plots from y≈0, and
      // plot.y − 1.5em put the whole strip off the canvas.
      const q = lineToY(t);
      // NOT ON THE TITLE, and not off the top of the chart. Upright this strip's
      // labels are centred on their own tick, so the topmost one is drawn half a
      // box above the plot's ceiling — and on a chart whose chrome has squeezed
      // the plot to the frame's edge that is 7.1pt above the canvas at an 18pt
      // font. The same per-tick answer the primary value axis already gives: a
      // tick that cannot be labelled inside the chart keeps its gridline and
      // loses its number.
      if (!H && printsOnTitle(cfg, style, q - fs * 0.7)) continue;
      // And not on anything the base chart already drew — see `landsOnSomething`.
      const tx = H
        ? q - fs * 1.7 * tickScale2 + stripShift
        : Math.max(0, Math.min(plot.x + plot.w + 2, cfg.width - boxW));
      const ty = H ? Math.max(0, plot.y - fs * 1.5 * tickScale2) : q - fs * 0.7 * tickScale2;
      if (landsOnSomething(tx, ty, boxW, fs * 1.4 * tickScale2)) continue;
      nodes.push({
        kind: "text",
        // No gutter is reserved for this strip, so on a column chart whose plot
        // runs to the canvas edge it started 2pt from it and every tick label
        // was drawn off the chart — where the frame-clip then removed it and the
        // axis had no labels at all. Overlapping the plot's last few points is
        // the cheaper failure.
        //
        // Sideways the correction is `stripShift`, applied to every label alike;
        // clamping them one at a time is what closed the gaps. Upright they all
        // share one x, so the clamp there already moves the strip as a block.
        x: tx,
        y: ty,
        w: boxW,
        h: fs * 1.4 * tickScale2,
        text: formatNumber(t, fmt2),
        fontSize: fs * 0.9 * tickScale2,
        color: style.mutedText,
        align: H ? "center" : "left",
        valign: "middle",
        name: "secondary-axis",
      });
    }
  }
  const fmt = resolveFormat(
    lines.flatMap((s) => s.values.filter((v): v is number => v != null)),
    cfg.numberFormat,
  );
  /**
   * ONE PRECISION PER SERIES WHEN THE SERIES HAVE THEIR OWN AXES.
   *
   * `fmt` above is resolved over every line series at once, which is right for a
   * shared axis: the points are read against one scale and one tick strip, so
   * they must round the same way. It is wrong for `combo.lineAxes:
   * "independent"`, where each line is zoomed to its own range and NO numeric
   * axis is drawn — the block below says so itself: "the point labels carry the
   * real values since there is no shared numeric axis to read".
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
  const lineFmts = lines.map((s) =>
    independent
      ? resolveFormat(
          s.values.filter((v): v is number => v != null),
          cfg.numberFormat,
        )
      : fmt,
  );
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
  const pointText = (li: number, c: number, v: number): string =>
    pointLabelText(decor, v, lines[li].name, cfg.data.categories[c], lineFmts[li]) || formatNumber(v, lineFmts[li]);
  /**
   * Each line's value→coordinate map, hoisted out of the draw loop.
   *
   * It was computed inside `lines.forEach`, which was fine while nothing else
   * needed it. The sideways row fit below has to know where EVERY series lands
   * at a category before any of them is drawn, and re-deriving the mapping there
   * would be the same arithmetic written twice — two copies that agree until one
   * is edited, which is how a fit comes to measure a label the chart does not
   * draw.
   */
  const toYs = lines.map((s) => {
    // Independent axis: zoom this line to its own value range (a nice-ticked
    // [min,max]) so its shape is visible whatever its units; the point labels
    // carry the real values since there is no shared numeric axis to read.
    const nums = s.values.filter((v): v is number => v != null);
    const ownTicks = independent && nums.length ? niceTicks(Math.min(...nums), Math.max(...nums)) : [0, 1];
    const lo = ownTicks[0];
    const hi = ownTicks[ownTicks.length - 1];
    return independent
      ? H
        ? (v: number) => anchors.plot.x + ((v - lo) / (hi - lo || 1)) * anchors.plot.w
        : (v: number) => anchors.plot.y + anchors.plot.h - ((v - lo) / (hi - lo || 1)) * anchors.plot.h
      : lineToY;
  });
  const labelOnAll = decor.segmentLabels || independent;

  /**
   * Sideways, how big each point label may be given the OTHER SERIES' labels on
   * the same category row. Zero means it is not drawn.
   *
   * `pointFs` bounds these by the row pitch, which is the right bound for one
   * label per row and no bound at all for ten. A horizontal combo with ten line
   * series draws ten numbers along one row, positioned by value, and they ran
   * through each other — the entire remaining `combo-label` residue in the
   * variant sweep, 97 pairs on a single chart shape.
   *
   * Upright this does not arise: there each series' label hangs above its own
   * mark and the crowding is between CATEGORIES, which `neighbourFs` handles.
   *
   * Shrink, then drop, and nothing moves — as everywhere else. Two series whose
   * values nearly coincide cannot both be labelled at any size, and that is the
   * honest answer: their marks are on top of each other too, so a number beside
   * them names neither.
   */
  const rowFs: number[][] = (() => {
    const blank = lines.map((s) => s.values.map(() => pointFs));
    if (!labelOnAll || pointFs <= 0 || lines.length < 2) return blank;
    const out = lines.map((s) => s.values.map(() => 0));
    for (let c = 0; c < anchors.categoryX.length; c++) {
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
  })();

  /** Upright line names, collected for one shared spread down the gutter. */
  const gutterExtras: GutterName[] = [];
  /**
   * Where the merge does not run (a secondary axis shares the strip), each line
   * draws its own name — and every name is ALSO kept here, so that if one of them
   * finds nowhere to stand the strip can still be laid out in one pass. See
   * `uprightNameSlot` and the spread below.
   */
  const spareExtras: GutterName[] = [];
  /** What each homeless name does if the strip cannot be laid out in one pass: shrink into whatever room there is. */
  const homeless: (() => void)[] = [];
  const names = ownNamePlacer(nodes, cfg, style, decor);
  lines.forEach((s, li) => {
    const color = seriesColor(style, cols.length + li, s.color);
    const toY = toYs[li];
    const labelOn = labelOnAll;
    // A marker series is this same overlay minus the connecting segments: the
    // values are per-category facts (a benchmark, a target, a consensus), and a
    // line between them would claim they interpolate. The mark is a little
    // larger, since it has no line to carry it.
    const markersOnly = s.type === "marker";

    /**
     * How big each of this line's point labels may be, given the ones beside it.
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
    const neighbourFs: number[] = (() => {
      if (H) return s.values.map(() => pointFs);
      const drawn = s.values.map((v, c) => v != null && c < anchors.categoryX.length);
      // Width at one point, so the pair constraint solves for size directly:
      // two centred labels clear when their half-widths together fit the gap,
      // i.e. size <= 2 * gap / (emWidth(a) + emWidth(b)).
      const em = s.values.map((v, c) => (drawn[c] ? textWidth(pointText(li, c, v as number), 1) : 0));
      return s.values.map((_v, c) => {
        if (!drawn[c]) return 0;
        let worst = Infinity;
        for (const j of [prevDrawn(drawn, c), nextDrawn(drawn, c)]) {
          if (j < 0) continue;
          const gap = Math.abs(anchors.categoryX[j] - anchors.categoryX[c]);
          worst = Math.min(worst, bandFontSize(pointFs, 2 * gap, em[c] + em[j]));
        }
        // A lone point has no neighbour to yield to.
        return worst === Infinity ? pointFs : worst;
      });
    })();

    let prev: { x: number; y: number } | null = null;
    let last: { x: number; y: number } | null = null;
    s.values.forEach((v, c) => {
      if (v == null || c >= anchors.categoryX.length) {
        prev = null;
        return;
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
      const comboText = pointText(li, c, v);
      // The 60pt it always used is a NUMBER's box. The label can be a name now (see
      // `pointText`), and capped at 60 a "Packaging damage" that fits the room
      // beside its mark was not drawn at all: the cap decided that, not the room.
      // So a label that carries a name is as wide as the name needs. The plain
      // number keeps exactly the box it had, which is the only reason this is
      // asked of the text and not of `Math.max(60, ink)` for every label: a number
      // wider than 60pt (six digits at 20pt) is dropped by that cap today, and
      // whether it should be is not this change's to decide.
      const labelCap =
        comboText === formatNumber(v, lineFmts[li]) ? 60 : Math.max(60, textWidth(comboText, rowFs[li][c]));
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
      if (labelOn && pointFs > 0 && (H ? rowFs[li][c] >= MIN_LABEL_FS && besideFits : uprightPointFs >= MIN_LABEL_FS)) {
        // Categories run down a bar chart, so a label ABOVE its point would sit
        // on the neighbouring category's row; put it beside the mark instead.
        nodes.push(
          beside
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
                color: independent ? color : style.text,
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
                color: independent ? color : style.text,
                align: "center",
                valign: "bottom",
                name: `combo-label-${li}-${c}`,
              },
        );
      }
      prev = pt;
      last = pt;
    });
    if (decor.seriesLabels && last != null) {
      const end: { x: number; y: number } = last;
      // The combo line's own series label, with the gutter fit `seriesLabelNodes`
      // now does for the column one — this is the same node under a different
      // name, and it overflowed the same way.
      // Same missing gutter as the secondary axis above: a plot that reaches the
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
      const lw = H ? 80 : gutter >= MIN_LABEL_FS * 3 ? gutter : Math.max(fs * 3.4, gutter);
      const lx = H
        ? Math.max(0, Math.min(end.x - 40, cfg.width - 80))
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
      while (lf > 5 && textWidth(s.name, lf) > lw) lf -= 0.5;
      let nameY = H
        ? horizontalNameY(end.y, nameFs, cfg.height, rowPitch)
        : uprightNameY(end.y, fs, cfg.height, titleInkBottom(cfg, style));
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
      /**
       * UPRIGHT, WHERE THE GUTTER IS MERGED, THIS NAME IS NOT DRAWN HERE AT ALL —
       * it is handed to the gutter layout below and spread with the column names,
       * in one pass over every name in the strip. See `gutterExtras`.
       *
       * Sideways it stays: there the name sits ON the plot beside the line's last
       * point, in a row of its own, and shares nothing with the column names.
       *
       * AND IT STAYS WHERE THE MERGE DOES NOT RUN. The merge needs an upright
       * chart whose base published where its names were anchored — only
       * `layoutColumns` does, so a waterfall, mekko or area base has nothing to
       * merge with — and one that does not carry the secondary axis in the same
       * strip, for the reason given at the spread below. This test was `if (!H)`,
       * which handed the name of every upright combo to a spread that then
       * refused those, so a secondary axis, a pareto, and a 100%, mekko,
       * waterfall or area base never drew the line's name at all: six slides of
       * the shipped deck. The loop that collects the names and the gate that
       * emits them have to be one test, and now the gate is "something was
       * collected".
       */
      const extra: GutterName = {
        name: s.scenario ? `${s.name} (${s.scenario})` : s.name,
        color,
        y: end.y,
        nodeName: `combo-series-label-${li}`,
      };
      if (!H && !secondary && result.anchors.seriesLabelAnchors) {
        gutterExtras.push(extra);
        return;
      }
      if (!H && result.anchors.seriesLabelAnchors) spareExtras.push(extra);
      /** The name at `y`, drawn at size `f`. */
      const emitName = (y: number, f: number) => {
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
          text: clipToWidth(s.name, f, lw),
          fontSize: f,
          color: style.text,
          align: H ? "center" : "left",
          valign: "middle",
          name: `combo-series-label-${li}`,
        };
        nodes.push(nameNode);
        if (!H) names.book(nameNode, end.y, li);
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
        const stands = (from: number, to: number) => names.slot(natural, end.y, li, s.name, from, to, lx, lw);
        nameY = stands(lf, lf)?.y ?? null;
        if (nameY == null)
          homeless.push(() => {
            const hit = stands(lf - 0.5, MIN_LABEL_FS);
            if (hit) emitName(hit.y, hit.f);
          });
      }
      const nameBox = { x: lx, y: nameY ?? 0, w: lw, h: nameFs * 1.4 };
      if (nameFs > 0 && nameY != null && !legendNamesItAndSomethingIsInTheWay(nodes, s.name, nameBox))
        emitName(nameY, lf);
    }
  });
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
  const spread = gutterExtras.length ? gutterExtras : homeless.length ? spareExtras : [];
  const spreadApplied =
    spread.length > 0 && applyGutterSpread(nodes, colCfg, style, result.anchors, spread, spread === spareExtras);
  // No spread to be had, so each name without a place shrinks into the room there
  // is — down to the size below which no label in this engine is drawn — and is
  // left out only if there is none at that size either.
  if (!spreadApplied) for (const shrink of homeless) shrink();
  return result;
}
