/**
 * The base chart of a combo — what its series are made of, the scale the base and the
 * lines share, and the base laid out from them. Split out of `column-combo.ts`.
 */
import type { ChartConfig, ChartStyle, Decorations, Series } from "../types";
import { niceTicks, tickStepFloor } from "../format";
import { seriesColor } from "../style";
import { maxOf, minOf } from "../agg";
import { layoutWaterfall, detailParents } from "./waterfall";
import { layoutMekko } from "./mekko";
import { layoutLine } from "./line";
import { layoutColumns, type LayoutResult } from "./column";
import { decadeUnder, logFloor } from "./frame";
import { lineNumberFormat, secondaryStripRoom } from "./combo-axis";

/** What a combo is made of, worked out from its config alone. */
export interface ComboPlan {
  /** Drawn over the columns. */
  lines: Series[];
  /** Drawn as the base chart. */
  cols: Series[];
  /** The base chart: stacked (default), clustered, 100%, waterfall, mekko or area. */
  columnsKind: NonNullable<NonNullable<ChartConfig["combo"]>["columns"]>;
  /**
   * Each line gets its own scale (labelled, no shared secondary-axis ticks) — for
   * dashboards mixing unlike units.
   */
  independent: boolean;
  /**
   * The lines get their own right-hand scale. A 100% / mekko base forces it (they
   * expose no value→y map, so a line needs its own axis); independent axes replace
   * the shared secondary axis.
   */
  secondary: boolean;
  lineMin: number;
  lineMax: number;
  /** The config the base chart is laid out from: the columns alone, on the scale the lines need. */
  colCfg: ChartConfig;
}

/** Drawn over the columns rather than as one: a line, or bare markers. */
const isOverlay = (s: Series) => s.type === "line" || s.type === "marker";

/**
 * Which series are lines and which columns. Series with `type: "line"` (or `"marker"`)
 * become lines; if none is marked, the last series does.
 */
function splitComboSeries(all: Series[]): { lines: Series[]; cols: Series[] } {
  const marked = all.some(isOverlay);
  const nSeries = all.length;
  // Unmarked combo: the last series is the line, the rest are columns. A lone
  // series is a plain column, not both a column *and* a line (which would
  // double-render it).
  const lines = marked ? all.filter(isOverlay) : nSeries > 1 ? all.slice(-1) : [];
  const cols = marked ? all.filter((s) => !isOverlay(s)) : nSeries > 1 ? all.slice(0, nSeries - 1) : all;
  return { lines, cols };
}

/**
 * The highest and lowest level a waterfall base reaches, from the columns' running
 * total — which the per-category positive sum understates.
 */
function waterfallRange(cfg: ChartConfig, cols: Series[]): { max: number; min: number } {
  const totals = new Set(cfg.waterfall?.totalIndices ?? []);
  const spacers = new Set(cfg.waterfall?.spacerIndices ?? []);
  const detailOf = detailParents(cfg);
  let running = 0;
  let started = false;
  let max = 0;
  let min = 0;
  cfg.data.categories.forEach((_, c) => {
    // Match waterfallChain exactly: totals redraw the running level (no advance),
    // spacers carry it across unchanged, and detail-group columns decompose their
    // parent IN PLACE — none advance the chain. Counting spacer/detail columns
    // here overstated the peak, so the line-overflow stretch never fired and a
    // taller shared-axis line clipped off the top. Every column series
    // contributes to a real step (layoutWaterfall stacks them all).
    const step = cols.reduce((a, s) => a + (s.values[c] ?? 0), 0);
    if (!totals.has(c) && !spacers.has(c) && !detailOf.has(c)) {
      running += step;
      started = true;
    } else if (totals.has(c) && !spacers.has(c) && !started) {
      // A total with nothing before it is the opening level, as `waterfallChain` draws it.
      running = step;
      started = true;
    }
    max = Math.max(max, running);
    min = Math.min(min, running);
  });
  return { max, min };
}

/**
 * The scale the waterfall base is asked for when a shared-axis line reaches past what
 * its bars do: stretched up for a line above the cumulative peak, down for one below
 * the trough, and left exactly as authored otherwise — to preserve existing layouts.
 */
function waterfallScale(
  cfg: ChartConfig,
  cols: Series[],
  p: Pick<ComboPlan, "secondary" | "independent" | "lineMin" | "lineMax">,
): ChartConfig["scale"] {
  const { lineMin, lineMax } = p;
  const minStep = tickStepFloor(cfg.numberFormat);
  // Waterfall columns reach their running cumulative total, not the per-category
  // positive sum, so `stackMax` understates them; track the cumulative peak so a
  // shared-axis line taller than it isn't clipped off the top of the plot.
  const wf = waterfallRange(cfg, cols);
  // A shared-axis line that overflows the waterfall's cumulative peak needs the
  // column scale stretched to fit it (only then — otherwise leave the
  // waterfall's own auto scale untouched to preserve existing layouts).
  const shared = !p.secondary && !p.independent;
  const overflow = shared && cfg.scale?.max == null && lineMax > wf.max;
  // The mirror case #157 missed: a shared-axis line dipping BELOW the waterfall's
  // running trough (or below 0) needs the floor stretched down, or its low points
  // plot off the bottom of the plot.
  const underflow = shared && cfg.scale?.min == null && lineMin < wf.min;
  // Overflow keeps its exact prior form (snapshot-neutral); underflow only adds a
  // min. When both fire, one niceTicks over the combined range keeps ticks aligned.
  // None of the three takes a floor of 1 any more (see `sharedFloor`): each only
  // fires with a line that actually reaches past the waterfall, so the range is
  // never empty, and a line below 1 is stretched to its own top, not to 1.
  if (overflow && underflow) {
    const t = niceTicks(Math.min(lineMin, wf.min), Math.max(lineMax, wf.max), 5, minStep);
    return { ...cfg.scale, min: t[0], max: t[t.length - 1] };
  }
  if (overflow) return { ...cfg.scale, max: niceTicks(0, Math.max(lineMax, wf.max), 5, minStep).pop() };
  if (underflow)
    return { ...cfg.scale, min: niceTicks(Math.min(lineMin, wf.min), Math.max(lineMax, wf.max), 5, minStep)[0] };
  return cfg.scale;
}

/**
 * The top tick of the scale a combo's columns and lines share, with room over the
 * highest line point for its label when the line is what sets the top.
 *
 * The nice top of `max(stack, line)` can sit right ON the line's peak (a line
 * reaching 6 on a 0..6 axis), which left the peak's label no band between the
 * mark and the top of the plot: it was shrunk to 6pt and its box started above
 * the chart. The axis is stretched until the band over the peak holds one label
 * (its height as a share of an estimated plot height), so the label keeps the
 * chart's size. Not asked for when the columns reach higher than the line, when
 * labels are off, or for a horizontal combo (labels sit beside their marks).
 */
function sharedTop(cfg: ChartConfig, stackMax: number, lineMax: number): number | undefined {
  const step = tickStepFloor(cfg.numberFormat);
  const top = niceTicks(0, Math.max(stackMax, lineMax), 5, step).pop();
  if (top == null || cfg.horizontal || cfg.decorations?.segmentLabels === false) return top;
  if (!(lineMax > 0) || lineMax < stackMax) return top;
  const band = (cfg.style?.fontSize ?? 10) * 1.8;
  const share = Math.min(0.5, band / (cfg.height * 0.6));
  if ((top - lineMax) / top >= share) return top;
  return niceTicks(0, lineMax / (1 - share), 5, step).pop();
}

/**
 * The config the base chart is laid out from, with the scale it shares with the lines.
 *
 * One shared scale: whichever of column extent / line values reaches higher.
 */
function comboColumnConfig(
  cfg: ChartConfig,
  cols: Series[],
  p: Omit<ComboPlan, "colCfg" | "lines" | "cols">,
): ChartConfig {
  const { columnsKind, secondary, independent } = p;
  // Independent line axes give every line its own scale, so the lines have no say in
  // the columns': a line in the thousands over columns of 4..6 must not stretch the
  // column axis to 6000 and draw the columns a fraction of a point tall.
  const lineMin = independent ? 0 : p.lineMin;
  const lineMax = independent ? 0 : p.lineMax;
  const numbers = (ss: Series[]) => ss.flatMap((s) => s.values.filter((v): v is number => v != null));
  const stackMax =
    columnsKind === "clustered"
      ? maxOf(numbers(cols), 0)
      : maxOf(
          cfg.data.categories.map((_, c) => cols.reduce((a, s) => a + Math.max(0, s.values[c] ?? 0), 0)),
          0,
        );
  // A shared-axis line can also dip BELOW the column base — e.g. a negative
  // overlay over all-positive or all-zero bars. The column scale floors at its
  // own data only, so without this the line plots far off the bottom of the plot
  // (a fuzz-found overshoot). Mirror the max-overflow fix: drop the shared floor
  // to the line, but only when it actually reaches lower than the columns would,
  // so combos whose bars already run more negative are left untouched.
  const colMin =
    columnsKind === "clustered"
      ? minOf(numbers(cols), 0)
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
  const sharedFloor =
    lineMin < colMin
      ? niceTicks(lineMin, Math.max(stackMax, lineMax), 5, tickStepFloor(cfg.numberFormat))[0]
      : undefined;
  // A logarithmic axis has a power of ten for its foot: the one under the lowest number drawn on it, the lines' among them.
  const logs = cfg.logScale && !cfg.horizontal && columnsKind === "clustered";
  const lowest = logs ? logFloor(numbers(independent ? cols : cfg.data.series), 0) : 0;
  return {
    ...cfg,
    kind: columnsKind,
    data: { ...cfg.data, series: cols },
    scale:
      columnsKind === "stacked100"
        ? undefined
        : columnsKind === "mekko"
          ? cfg.scale
          : columnsKind === "waterfall"
            ? waterfallScale(cfg, cols, p)
            : secondary
              ? cfg.scale
              : {
                  ...cfg.scale,
                  min: cfg.scale?.min ?? (lowest > 0 ? decadeUnder(lowest) : sharedFloor),
                  max: cfg.scale?.max ?? sharedTop(cfg, stackMax, lineMax),
                },
  };
}

export function comboPlan(cfg: ChartConfig): ComboPlan {
  const { lines, cols } = splitComboSeries(cfg.data.series);
  const columnsKind = cfg.combo?.columns ?? "stacked";
  const independent = cfg.combo?.lineAxes === "independent" && lines.length >= 1;
  // Mekko (% normalised) and 100% columns expose no value→y map, so a line
  // needs its own axis; waterfall and column bases carry a shared scale.
  const noPrimaryAxis = columnsKind === "stacked100" || columnsKind === "mekko";
  const lineValues = lines.flatMap((s) => s.values.filter((v): v is number => v != null));
  const axes = {
    columnsKind,
    independent,
    // Secondary axis: line series get their own right-hand scale. A 100% / mekko
    // base forces it. Independent axes replace the shared secondary axis.
    secondary: (!!cfg.secondaryAxis || noPrimaryAxis) && !independent,
    lineMax: maxOf(lineValues, 0),
    lineMin: minOf(lineValues, 0),
  };
  return { lines, cols, ...axes, colCfg: comboColumnConfig(cfg, cols, axes) };
}

/**
 * The variance tier written against the COLUMNS' indexing. `variance.actual` and
 * `.reference` index the config's series, but the base layout is handed the columns
 * alone, so with a line typed before them the same numbers named other series (or
 * none, and the tier vanished). Dropped when either names a line: a line is not a
 * column and has no bar to compare.
 */
function columnVariance(cfg: ChartConfig, cols: Series[], v: Decorations["variance"]): Decorations["variance"] {
  if (!v) return v;
  const at = (i: number) => cols.indexOf(cfg.data.series[i]);
  const actual = at(v.actual);
  const reference = at(v.reference);
  return actual < 0 || reference < 0 ? undefined : { ...v, actual, reference };
}

/**
 * The base chart of a combo — columns, waterfall, mekko or area — laid out from
 * `plan.colCfg`, declaring the lines to its legend.
 */
export function comboBaseLayout(
  cfg: ChartConfig,
  style: ChartStyle,
  decor: Decorations,
  plan: ComboPlan,
): LayoutResult {
  const { lines, cols, colCfg, columnsKind } = plan;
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
    variance: columnVariance(cfg, cols, decor.variance),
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
  const result = baseAt(colCfg);
  // An upright secondary axis whose numbers the strip beside the plot cannot hold
  // takes its own gutter from the plot (`secondaryStripRoom`): the base is laid out
  // again, narrower, and the strip stands in what that frees.
  const stripRoom = plan.secondary
    ? secondaryStripRoom(
        plan.lineMin,
        plan.lineMax,
        lineNumberFormat(cfg),
        style.fontSize,
        result.anchors.plot,
        cfg.width,
      )
    : 0;
  return stripRoom > 0 && !cfg.horizontal ? baseAt({ ...colCfg, width: cfg.width - stripRoom }) : result;
}
