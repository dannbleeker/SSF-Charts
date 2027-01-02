/**
 * The base chart of a combo (what its series are made of, the scale the base and the lines share, and the base laid
 * out from them). Split out of `column-combo.ts`.
 */
import type { ChartConfig, ChartStyle, Decorations, Series } from "../types";
import { niceTicks, ticksFromSetEnds, tickStepFloor } from "../format";
import { seriesColor } from "../style";
import { maxOf, minOf } from "../agg";
import { stackExtent } from "./totals";
import { layoutWaterfall, waterfallExtent } from "./waterfall";
import { layoutMekko } from "./mekko";
import { layoutLine } from "./line";
import { layoutColumns, type LayoutResult } from "./column";
import { splitComboSeries } from "../combo-split";
import {
  CHART_WIDTH,
  STRIP_ABOVE,
  decadeUnder,
  drawsLogAxis,
  logFloor,
  pointLabelLines,
  printedSeriesName,
} from "./frame";
import { extraLinesHeight } from "../scene";
import { SECONDARY_ROW, differenceArrowEnd, lineNumberFormat, secondaryStripRoom } from "./combo-axis";

/** What a combo is made of, worked out from its config alone. */
export interface ComboPlan {
  /** Drawn over the columns. */
  lines: Series[];
  /** Drawn as the base chart. */
  cols: Series[];
  /** The base chart: stacked (default), clustered, 100%, waterfall, mekko or area. */
  columnsKind: NonNullable<NonNullable<ChartConfig["combo"]>["columns"]>;
  /** Each line gets its own scale (labelled, no shared secondary-axis ticks), for dashboards mixing unlike units. */
  independent: boolean;
  /**
   * The lines get their own right-hand scale. A 100% / mekko base forces it (they expose no value→y map); independent
   * axes replace the shared secondary axis.
   */
  secondary: boolean;
  lineMin: number;
  lineMax: number;
  /** The highest line value as it stands, with no zero taken in; none where the lines hold no value. */
  lineTop?: number;
  /** The config the base chart is laid out from: the columns alone, on the scale the lines need. */
  colCfg: ChartConfig;
}

/**
 * The scale the waterfall base is asked for when a shared-axis line reaches past what its bars do: stretched up for a
 * line above the cumulative peak, down for one below the trough, and left exactly as authored otherwise.
 */
function waterfallScale(
  cfg: ChartConfig,
  cols: Series[],
  p: Pick<ComboPlan, "secondary" | "independent" | "lineMin" | "lineMax">,
): ChartConfig["scale"] {
  const { lineMin, lineMax } = p;
  const minStep = tickStepFloor(cfg.numberFormat);
  // Waterfall columns reach their running cumulative total, not the per-category positive sum, so `stackMax`
  // understates them: the cumulative peak is tracked so a shared-axis line taller than it is not clipped.
  const wf = waterfallExtent({ ...cfg, data: { ...cfg.data, series: cols } });
  // Only a shared-axis line that overflows the cumulative peak stretches the scale; otherwise the waterfall's own
  // auto scale is left untouched.
  const shared = !p.secondary && !p.independent;
  const overflow = shared && cfg.scale?.max == null && lineMax > wf.max;
  const underflow = shared && cfg.scale?.min == null && lineMin < wf.min;
  // The mirror case: a line dipping BELOW the running trough (or below 0) needs the floor stretched down, or its low
  // points plot off the bottom. When both fire, one niceTicks over the combined range keeps ticks aligned. None takes
  // a floor of 1 (see `sharedFloor`): each fires only with a line that reaches past the waterfall, so the range is
  // never empty.
  if (overflow && underflow) {
    const t = niceTicks(Math.min(lineMin, wf.min), Math.max(lineMax, wf.max), 5, minStep);
    return { ...cfg.scale, min: t[0], max: t[t.length - 1] };
  }
  if (overflow) return { ...cfg.scale, max: ticksFromSetEnds(cfg.scale, 0, Math.max(lineMax, wf.max), minStep).pop() };
  if (underflow)
    return {
      ...cfg.scale,
      min: ticksFromSetEnds(cfg.scale, Math.min(lineMin, wf.min), Math.max(lineMax, wf.max), minStep)[0],
    };
  return cfg.scale;
}

/**
 * The top tick of the scale a combo's columns and lines share, with room over the highest line point for its label
 * when the line is what sets the top.
 *
 * The nice top of `max(stack, line)` can sit right ON the line's peak, leaving its label no band between the mark and
 * the top of the plot. The axis is stretched until the band over the peak holds one label (its height as a share of
 * an estimated plot height), so the label keeps the chart's size. Not asked for when the columns reach higher than
 * the line, when labels are off, or for a horizontal combo (labels sit beside their marks).
 */
function sharedTop(cfg: ChartConfig, stackMax: number, lineMax: number, low: number): number | undefined {
  const step = tickStepFloor(cfg.numberFormat);
  const top = ticksFromSetEnds(cfg.scale, 0, Math.max(stackMax, lineMax), step).pop();
  const roomy = topWithLabel(cfg, stackMax, lineMax, cfg.scale?.min ?? low);
  return top == null || top >= roomy ? top : ticksFromSetEnds(cfg.scale, 0, roomy, step).pop();
}

/** The highest value of the columns and the lines together, raised where a line's own label has to stand over it. */
function topWithLabel(cfg: ChartConfig, stackMax: number, lineMax: number, floor: number): number {
  // A logarithmic axis ends on a power of ten: headroom reckoned in points of value would add an empty decade, and the
  // line chart adds none either.
  const none = cfg.horizontal || cfg.decorations?.segmentLabels === false || drawsLogAxis(cfg);
  if (none || !(lineMax > 0) || lineMax < stackMax) return Math.max(stackMax, lineMax);
  const fs = cfg.style?.fontSize ?? 10;
  const names = splitComboSeries(cfg.data.series).lines.map(printedSeriesName);
  const band = fs * 1.8 + extraLinesHeight(pointLabelLines(cfg.decorations ?? {}, names, cfg.data.categories), fs);
  const share = Math.min(0.5, band / (cfg.height * 0.6));
  // The band is a share of the plot, which starts at the axis floor and not at zero.
  return floor + (lineMax - floor) / (1 - share);
}

/** The config the base chart is laid out from, with the one scale shared by the columns and the lines. */
function comboColumnConfig(
  cfg: ChartConfig,
  cols: Series[],
  p: Omit<ComboPlan, "colCfg" | "lines" | "cols">,
): ChartConfig {
  const { columnsKind, secondary, independent } = p;
  // Independent line axes give every line its own scale, so the lines have no say in the columns': a line in the
  // thousands over columns of 4..6 must not stretch the column axis to 6000.
  const lineMin = independent ? 0 : p.lineMin;
  const lineMax = independent ? 0 : p.lineMax;
  const numbers = (ss: Series[]) => ss.flatMap((s) => s.values.filter((v): v is number => v != null));
  // Only stacked columns read `stack`; the area and the waterfall under a line are one pile.
  const piled = columnsKind === "stacked" ? cols : cols.map((s) => ({ ...s, stack: 0 }));
  const { min: colMin, max: stackMax } =
    columnsKind === "clustered"
      ? { min: minOf(numbers(cols), 0), max: maxOf(numbers(cols), 0) }
      : stackExtent(piled, cfg.data.categories.length);
  // NO FLOOR OF 1 on any of the shared/secondary ranges below: `stackMax` and `lineMax` are seeded at 0 and
  // `niceTicks(0, 0)` answers [0, 1], so an all-zero combo has its guard, while a `1` on top would force every combo
  // whose data is below 1 onto a 0..1 axis, so the unit would set the picture.
  // A shared-axis line can also dip BELOW the column base (a negative overlay over all-positive bars), and the column
  // scale floors at its own data only. So the shared floor drops to the line, but only when it reaches lower than the
  // columns would.
  const sharedFloor =
    lineMin < colMin
      ? ticksFromSetEnds(cfg.scale, lineMin, Math.max(stackMax, lineMax), tickStepFloor(cfg.numberFormat))[0]
      : undefined;
  // A logarithmic axis has a power of ten for its foot: the one under the lowest number drawn on it, the lines' among
  // them.
  const logs = drawsLogAxis(cfg);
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
                  max: cfg.scale?.max ?? sharedTop(cfg, stackMax, lineMax, Math.min(0, colMin, lineMin)),
                },
  };
}

const COLUMN_KINDS: ComboPlan["columnsKind"][] = ["stacked", "clustered", "stacked100", "waterfall", "mekko", "area"];

/** What the lines stand on. A word that is none of them is stacked columns, for the drawing and for Same scale alike. */
const comboColumns = (cfg: ChartConfig): ComboPlan["columnsKind"] =>
  COLUMN_KINDS.find((k) => k === cfg.combo?.columns) ?? "stacked";

export function comboPlan(cfg: ChartConfig): ComboPlan {
  const { lines, cols } = splitComboSeries(cfg.data.series);
  const columnsKind = comboColumns(cfg);
  const independent = cfg.combo?.lineAxes === "independent" && lines.length >= 1;
  // Mekko (% normalised) and 100% columns expose no value→y map, so a line needs its own axis.
  const noPrimaryAxis = columnsKind === "stacked100" || columnsKind === "mekko";
  const lineValues = lines.flatMap((s) => s.values.filter((v): v is number => v != null));
  const axes = {
    columnsKind,
    independent,
    // Secondary axis: the lines get their own right-hand scale; a 100% / mekko base forces it.
    secondary: (!!cfg.secondaryAxis || noPrimaryAxis) && !independent,
    lineMax: maxOf(lineValues, 0),
    lineMin: minOf(lineValues, 0),
    ...(lineValues.length ? { lineTop: maxOf(lineValues) } : {}),
  };
  return { lines, cols, ...axes, colCfg: comboColumnConfig(cfg, cols, axes) };
}

/** The columns of a combo, as the chart they are. */
export function comboColumnsChart(cfg: ChartConfig): ChartConfig {
  const { cols, columnsKind } = comboPlan(cfg);
  return { ...cfg, kind: columnsKind, data: { ...cfg.data, series: cols } };
}

/**
 * The range of a combo whose lines share the columns' axis, or null where they have one of their own. `columnsExtent` answers for
 * the columns alone, drawn as the chart they are. An extent describes the DATA, so the stored axis minimum plays no part in
 * it: one above the data gives way when drawn, and one Same Scale wrote itself is about to be replaced.
 */
export function comboExtent(
  cfg: ChartConfig,
  columnsExtent: (columns: ChartConfig) => { min: number; max: number } | null,
): { min: number; max: number } | null {
  const { secondary, independent, lineMin, lineMax } = comboPlan(cfg);
  if (secondary || independent) return null;
  const columns = columnsExtent(comboColumnsChart(cfg));
  const { min, max } = columns ?? { min: 0, max: 0 };
  return {
    min: Math.min(min, lineMin),
    max: topWithLabel(cfg, max, lineMax, Math.min(0, min, lineMin)),
  };
}

/**
 * The variance tier written against the COLUMNS' indexing. `variance.actual` and `.reference` index the config's
 * series, but the base layout is handed the columns alone, so with a line typed before them the same numbers would
 * name other series. Dropped when either names a line: a line has no bar to compare.
 */
function columnVariance(cfg: ChartConfig, cols: Series[], v: Decorations["variance"]): Decorations["variance"] {
  if (!v) return v;
  const at = (i: number) => cols.indexOf(cfg.data.series[i]);
  const actual = at(v.actual);
  const reference = at(v.reference);
  return actual < 0 || reference < 0 ? undefined : { ...v, actual, reference };
}

/** How often the gutter beside a difference arrow is widened: each turn leaves about a seventh of the gap before it. */
const GUTTER_TURNS = 4;

/**
 * The base chart of a combo (columns, waterfall, mekko or area) laid out from `plan.colCfg`, declaring the lines to
 * its legend.
 */
export function comboBaseLayout(
  cfg: ChartConfig,
  style: ChartStyle,
  decor: Decorations,
  plan: ComboPlan,
): LayoutResult {
  const { lines, cols, colCfg, columnsKind } = plan;
  /**
   * The lines, declared to the legend the column layout is about to draw: `colCfg` has them removed (they are drawn
   * afterwards) and the legend is built from it, so the combo's legend would name its columns and never its lines.
   * Coloured as the overlay paints them (`seriesColor(style, cols.length + li)`), so the chip is a miniature of the
   * line.
   */
  const decorWithLines: Decorations = {
    ...decor,
    variance: columnVariance(cfg, cols, decor.variance),
    legendAlso: decor.seriesLabels
      ? lines.map((s, li) => ({
          label: printedSeriesName(s),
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
  if (plan.secondary && cfg.horizontal) {
    // Sideways the secondary axis stands over the plot, where the legend and the title's foot are: a row of its own, while the bars keep most of the height.
    const row = style.fontSize * SECONDARY_ROW;
    return row <= result.anchors.plot.h / 4 ? baseAt({ ...colCfg, [STRIP_ABOVE]: row } as ChartConfig) : result;
  }
  // An upright secondary axis takes its own gutter from the plot where the strip beside it cannot hold the numbers.
  return plan.secondary ? withSecondaryGutter(cfg, style, decor, plan, result, baseAt) : result;
}

/**
 * The base chart laid out again, narrower, with the gutter `secondaryStripRoom` asks for, or `result` where it asks
 * none. A difference arrow past the last column moves in by LESS than the plot gives up (its column only narrows with
 * its slot), so the narrower chart is asked again until the numbers stand clear of the arrow.
 */
function withSecondaryGutter(
  cfg: ChartConfig,
  style: ChartStyle,
  decor: Decorations,
  plan: ComboPlan,
  result: LayoutResult,
  baseAt: (c: ChartConfig) => LayoutResult,
): LayoutResult {
  let out = result;
  let taken = 0;
  for (let turn = 0; turn < GUTTER_TURNS; turn++) {
    const { plot } = out.anchors;
    const arrowEnd = differenceArrowEnd(cfg, decor, out.anchors);
    const short = secondaryStripRoom(
      plan.lineMin,
      plan.lineMax,
      lineNumberFormat(cfg),
      style.fontSize,
      plot,
      cfg.width,
      maxOf(
        out.nodes.flatMap((n) => (n.kind === "rect" && n.x < plot.x + plot.w ? [n.x + n.w] : [])),
        0,
      ),
      arrowEnd,
    );
    // No more than the share of the chart one gutter may take, however often it is asked for.
    const room = Math.min(taken + short, cfg.width * 0.4);
    if (short <= 0 || room <= taken) break;
    taken = room;
    out = baseAt({ ...plan.colCfg, width: cfg.width - taken, [CHART_WIDTH]: cfg.width } as ChartConfig);
    // Only an arrow lags behind the plot: without one the first gutter is the whole answer.
    if (!arrowEnd) break;
  }
  return out;
}

export { splitComboSeries };
