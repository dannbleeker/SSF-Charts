/**
 * The legend of the column family: how a series mark is painted (IBCS scenario, pattern) and the row of chips that
 * keys it. Split out of `column.ts`.
 */
import type { ChartConfig, ChartStyle, Decorations, Series } from "../types";
import { extraLinesHeight, lineCount, textWidth, type SceneNode } from "../scene";
import { seriesColor } from "../style";
import { lerpColor, flatOver } from "../color";
import { legendSeriesIndexes, legendWrapWalk, printedSeriesName, seriesLegendLabels } from "./frame";

/** How one series' rectangles are painted, once IBCS notation is applied. */
export interface MarkPaint {
  fill: string;
  stroke?: string;
  strokeWidth?: number;
  pattern?: Series["pattern"];
}

/**
 * IBCS scenario notation restyles a series by the data's nature: PY a lighter solid, PL/BU an outlined/hollow bar, FC
 * a hatch. AC/none stay solid, carrying only the series' own `pattern`. Shared by the plotted segment and its legend
 * chip: a hollow PL bar keyed by a solid block hides the redundant encoding the notation exists to provide for
 * greyscale and colour-blind readers.
 */
export function markPaint(
  style: ChartStyle,
  fill: string,
  s: Pick<Series, "scenario" | "pattern">,
  baseStroke?: string,
  baseStrokeWidth?: number,
): MarkPaint {
  const paint: MarkPaint = { fill, stroke: baseStroke, strokeWidth: baseStrokeWidth, pattern: s.pattern };
  if (s.scenario === "PY") {
    paint.fill = lerpColor(style.background, flatOver(fill, style.background), 0.5);
  } else if (s.scenario === "PL" || s.scenario === "BU") {
    paint.fill = "none";
    paint.stroke = fill;
    paint.strokeWidth = 1.5;
  } else if (s.scenario === "FC") {
    // SVG keeps the true IBCS hatch, but `rect.pattern` is SVG-only: both PowerPoint renderers drop it, which would
    // make FC identical to AC. So the hatch is backed with a fill/border encoding all three renderers can express: a
    // light tint (distinct from PY's heavier 0.5) plus a series-coloured edge (distinct from PL/BU's hollow bar).
    paint.pattern = "diagonal";
    paint.fill = lerpColor(style.background, flatOver(fill, style.background), 0.75);
    paint.stroke = fill;
    paint.strokeWidth = 1;
  }
  return paint;
}

/** What a column kind draws its values as: bars, or the dot style that clustered columns alone take. */
export const columnBarStyle = (
  kind: ChartConfig["kind"],
  barStyle: Decorations["barStyle"],
): NonNullable<Decorations["barStyle"]> => (kind === "clustered" ? (barStyle ?? "bar") : "bar");

/** Whether this chart's marks are painted in the notation `markPaint` gives: the bars of columns that stack or cluster. */
function paintsNotation(cfg: ChartConfig): boolean {
  const combo = cfg.kind === "combo" ? (cfg.combo?.columns ?? "stacked") : undefined;
  if (combo && ["waterfall", "mekko", "area"].includes(combo)) return false;
  const kind = combo ?? cfg.kind;
  if (columnBarStyle(kind as ChartConfig["kind"], cfg.decorations?.barStyle) !== "bar") return false;
  return !!combo || kind === "stacked" || kind === "clustered" || kind === "stacked100";
}

/** A legend chip's paint: the notation where the marks have it, and a solid block where the marks are solid. */
export function chipPaint(
  cfg: ChartConfig,
  style: ChartStyle,
  fill: string,
  s: Pick<Series, "scenario" | "pattern">,
): MarkPaint {
  if (paintsNotation(cfg)) return markPaint(style, fill, s);
  return { fill, stroke: undefined, strokeWidth: undefined, pattern: undefined };
}

/** One legend entry: a coloured chip and a label. */
export interface LegendEntry {
  label: string;
  /** Chip fill, as the mark it labels is painted ("none" for a hollow bar). */
  color: string;
  /** Chip outline / hatch, so the chip is a miniature of that mark. */
  stroke?: string;
  strokeWidth?: number;
  pattern?: Series["pattern"];
  /** Node name for the text (defaults to `legend-${index}`). */
  name?: string;
}

/**
 * The legend's entries: this config's own series, then anything the layout has added through `decor.legendAlso`.
 * Shares `legendLabelsFor`'s list so the row drawn here and the band reserved for it cannot disagree about how many
 * entries there are.
 */
export function legendEntriesFor(cfg: ChartConfig, style: ChartStyle, decor: Decorations): LegendEntry[] {
  const kept = legendSeriesIndexes(cfg);
  const own: LegendEntry[] = seriesLegendLabels(cfg).map((label, k) => {
    const si = kept[k];
    const paint = chipPaint(cfg, style, seriesColor(style, si, cfg.data.series[si].color), cfg.data.series[si]);
    const look = { color: paint.fill, stroke: paint.stroke, strokeWidth: paint.strokeWidth, pattern: paint.pattern };
    // Named by the series, not by the place in the row: typing a number into a blank series must not move a nudge to another key.
    return { label, ...look, name: `legend-${si}` };
  });
  // `seriesLegendLabels` answers EMPTY for a single series, which is right when that is the whole chart and wrong when
  // a combo has taken the others out: one column and one line is a two-series chart, and both want naming.
  const base =
    own.length === 0 && (decor.legendAlso?.length ?? 0) > 0
      ? cfg.data.series.flatMap((s, si) => {
          if (!s.values.some((v) => v != null)) return [];
          const paint = chipPaint(cfg, style, seriesColor(style, si, s.color), s);
          return [
            {
              label: printedSeriesName(s),
              color: paint.fill,
              stroke: paint.stroke,
              strokeWidth: paint.strokeWidth,
              pattern: paint.pattern,
              name: `legend-${si}`,
            },
          ];
        })
      : own;
  const extras = (decor.legendAlso ?? []).map((e, i) => ({ ...e, name: `legend-${cfg.data.series.length + i}` }));
  return [...base, ...extras];
}

/**
 * Horizontal legend of coloured chips, wrapping to new rows so a chart with many series/groups never marches its
 * chips off the right edge (`opts.maxX`). Custom entries (group names, a "Peer range" swatch) come via `opts.entries`;
 * without them it legends the multi-series set from `seriesLegendLabels`. Without `maxX` it does not wrap.
 */
export function legendRow(
  cfg: ChartConfig,
  style: ChartStyle,
  x0: number,
  y: number,
  opts: { maxX?: number; entries?: LegendEntry[] } = {},
): SceneNode[] {
  const fs = style.fontSize;
  const nodes: SceneNode[] = [];
  const chip = fs * 0.7;
  const rowH = fs * 1.6;
  const maxX = opts.maxX ?? Infinity;
  const entries: LegendEntry[] =
    opts.entries ??
    seriesLegendLabels(cfg).map((label, k) => {
      const si = legendSeriesIndexes(cfg)[k];
      // Key the chip with the paint the marks actually get, not the raw series colour.
      const paint = chipPaint(cfg, style, seriesColor(style, si, cfg.data.series[si].color), cfg.data.series[si]);
      return {
        label,
        color: paint.fill,
        stroke: paint.stroke,
        strokeWidth: paint.strokeWidth,
        pattern: paint.pattern,
        name: `legend-${si}`,
      };
    });
  // The shared wrap walk (frame.ts), so the row count here matches what the frame reserved via legendRowCount.
  const slots = legendWrapWalk(
    entries.map((e) => e.label),
    fs,
    x0,
    maxX,
  );
  entries.forEach((e, si) => {
    const wLabel = textWidth(e.label, fs);
    const { x, row } = slots[si];
    const ry = y + row * rowH;
    const name = e.name ?? `legend-${si}`;
    // A name with a line break is as many pitches tall as it has lines: the walk has already put the rows under it
    // that far down, so the box grows to hold its lines and the chip rides the middle of the block it names.
    const grow = extraLinesHeight(lineCount(e.label), fs);
    // A row that starts below the foot of the chart is not drawn: a low chart has no room for all its names.
    if (ry + fs * 0.35 + grow / 2 + chip > cfg.height) return;
    nodes.push(
      {
        kind: "rect",
        x,
        y: ry + fs * 0.35 + grow / 2,
        w: chip,
        h: chip,
        fill: e.color,
        stroke: e.stroke,
        strokeWidth: e.strokeWidth,
        pattern: e.pattern,
        // By its text's own number, which is not its place in the row for every kind: the two are moved as one.
        name: name.replace("legend-", "legend-chip-"),
      },
      {
        kind: "text",
        x: x + chip + 3,
        y: ry,
        w: wLabel + 6,
        h: fs * 1.4 + grow,
        text: e.label,
        fontSize: fs,
        color: style.text,
        align: "left",
        valign: "middle",
        name,
      },
    );
  });
  return nodes;
}
