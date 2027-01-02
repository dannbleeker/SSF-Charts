import type { ChartConfig, ChartStyle, Decorations } from "../types";
import { ellipsizeName, extraLinesHeight, lineCount, nameBeside, textWidth, type SceneNode } from "../scene";
import { formatPercent, shareDecimals } from "../format";
import { inkOnCanvas, noDataFill } from "../color";
import { MIN_LABEL_FS, firstSeriesValues, footnoteH, titleHeight, titleNode } from "./frame";
import type { LayoutResult } from "./column";
import { seriesColor } from "../style";
import { maxOf, settledSum } from "../agg";

/** The most of the frame the legend may take beside the grid: the grid gets the rest. */
const LEGEND_SHARE = 0.4;

/** A single share's percentage, in sizes of the chart's font. */
const BIG_PCT = 2.6;

/** The width of the legend beside the grid: as wide as its longest row, up to its share of the frame. A single share is a big number over its name. */
function legendWidth(cfg: ChartConfig, entries: { name: string; pct: string }[], fs: number): number {
  const widest =
    entries.length === 1
      ? Math.max(textWidth(entries[0].pct, fs * BIG_PCT, true), textWidth(entries[0].name, fs))
      : Math.max(0, maxOf(entries.map((e) => textWidth(nameBeside(e.name, e.pct).trimEnd(), fs))));
  return Math.min(cfg.width * LEGEND_SHARE, widest + fs * 2.2);
}

/**
 * Waffle chart: a 10×10 unit grid where each cell is 1%, the honest part-to-whole for a single dominant share.
 * Categories are the parts (pie semantics, first series only), rounded to whole cells by largest remainder;
 * unassigned cells stay no-data gray. Cells fill from the bottom-left, row by row upward.
 *
 * Denominator: `100%=` row value when present, else the sum of the values, except a single category ≤100 with no
 * denominator, which reads as a literal percentage ("68" → 68 filled cells). A stated denominator below the parts' sum
 * is inconsistent and undrawable, so the sum wins.
 */
export function layoutWaffle(cfg: ChartConfig, style: ChartStyle, decor: Decorations): LayoutResult {
  const { data } = cfg;
  const fs = style.fontSize;
  const { plot: values, raw } = firstSeriesValues(data, data.categories.length);
  const sum = values.reduce((a, b) => a + b, 0);
  const single = data.categories.length === 1;
  const stated =
    data.hundredPercent?.[0] && data.hundredPercent[0] > 0
      ? data.hundredPercent[0]
      : single && sum <= 100
        ? 100
        : sum || 1;
  // A denominator smaller than the parts cannot be drawn: the quotas sum past 100 cells and the 100-cell cap would
  // truncate whichever categories came LAST, so two equal values got different areas while the legend printed the
  // same percent. Fall back to the parts' own sum so the picture and the printed shares agree.
  const denom = Math.max(stated, sum);

  // Whole cells per category via largest remainder, so the filled count is exactly round(100 · sum/denom).
  const quotas = values.map((v) => (v / denom) * 100);
  const cells = quotas.map(Math.floor);
  const target = Math.min(100, Math.round(quotas.reduce((a, b) => a + b, 0)));
  const byRemainder = quotas.map((q, i) => ({ r: q - Math.floor(q), i })).sort((a, b) => b.r - a.r);
  for (let k = 0; cells.reduce((a, b) => a + b, 0) < target && k < byRemainder.length; k++) {
    cells[byRemainder[k].i]++;
  }

  const titleH = titleHeight(cfg, style);
  const legendEntries = data.categories.map((name, c) => ({
    name,
    /**
     * A share DERIVED from an unknown is unknown: a blank cell must not read "0%", which states a measurement that
     * was never taken. A NEGATIVE part reaches the same "0%" by the same route (`values` is the CLAMPED array), and a
     * negative part has no share of a whole. The category keeps its name, so it stays visible as something the chart
     * could not place.
     */
    pct:
      raw[c] === null || raw[c]! < 0
        ? ""
        : formatPercent(values[c] / denom, shareDecimals(values[c] / denom, 0, 0.01), false, cfg.numberFormat?.locale),
    color: seriesColor(style, c, data.series[0]?.colors?.[c]),
  }));
  // Bounded, so one long name does not shrink the grid to a dot: the rows are cut to the room they have, below.
  const legendW = decor.seriesLabels === false ? 0 : legendWidth(cfg, legendEntries, fs);

  const footH = footnoteH(cfg, style, decor);
  const availH = cfg.height - titleH - footH - 8;
  /**
   * Hold a legend block of height `blockH` beside the grid: centred on the grid's middle where the frame can pay for
   * it, otherwise as close to that as the frame allows. The grid has a 20pt floor and the legend does not scale with
   * it, so on a short frame the block is TALLER than the square it is centred on. Sliding it is safe in a way
   * clipping is not: these labels are beside the grid, not anchored to any cell in it.
   */
  const legendBandY = (blockH: number) =>
    Math.max(0, Math.min(gy + gridSize / 2 - blockH / 2, cfg.height - footH - blockH));
  const availW = cfg.width - legendW - 8;
  const gridSize = Math.max(20, Math.min(availW, availH));
  const step = gridSize / 10;
  const cellSize = step * 0.86;
  const gx = 2;
  // Kept on the canvas: the grid has a 20pt floor, so on a frame whose title and footnote leave less than that the
  // centring would put it partly below the foot. The grid IS the chart, so it is clamped rather than shrunk further or
  // dropped.
  const gy = Math.max(0, Math.min(titleH + 4 + (availH - gridSize) / 2, cfg.height - gridSize));

  const nodes: SceneNode[] = [];
  const titleN = titleNode(cfg, style);
  if (titleN) nodes.push(titleN);

  // Cell colours in fill order: category 0 first, gray remainder.
  const fills: string[] = [];
  legendEntries.forEach((e, c) => {
    for (let k = 0; k < cells[c] && fills.length < 100; k++) fills.push(e.color);
  });
  while (fills.length < 100) fills.push(noDataFill(style.background));

  for (let k = 0; k < 100; k++) {
    const row = Math.floor(k / 10); // 0 = bottom row
    const col = k % 10;
    nodes.push({
      kind: "rect",
      x: gx + col * step,
      y: gy + (9 - row) * step,
      w: cellSize,
      h: cellSize,
      fill: fills[k],
      name: `waffle-cell-${k}`,
    });
  }

  /**
   * The font the legend block is drawn at. `legendBandY` slides the block to keep it on the canvas, and sliding cannot
   * help once the block is TALLER than the canvas: it is priced in the chart font (`fs * 4.8` for the big-number
   * treatment, `entries * fs * 1.7` for the chip rows) with nothing bounding it against the height it has to live in.
   * Shrunk to the room, then dropped past the floor; where the block already fits this is `fs` exactly.
   */
  const legendRoom = Math.max(0, cfg.height - footH - titleH);
  // A name with line breaks takes its lines: under the big number, or in a row that much taller.
  const moreEm = legendEntries.map((e) => extraLinesHeight(lineCount(e.name), 1));
  const legendBlockEm = single ? 4.8 + moreEm[0] : legendEntries.length * 1.7 + settledSum(moreEm);
  // Chips also need their width beside the grid, which a narrow frame's floored grid can leave none of.
  const chipRoom = single ? fs : (cfg.width - 4 - gridSize) / 2.3;
  const legendFs = Math.min(fs, chipRoom, legendRoom / (legendBlockEm || 1));
  // Legend: single category gets the big-number treatment, several get chips.
  if (legendW > 0 && legendFs >= MIN_LABEL_FS) {
    const fs = legendFs;
    const lx = gx + gridSize + fs;
    if (single) {
      // The big-number block spans fs*2.4 either side of the grid's middle: the percentage's box starts there and the
      // name's box ends fs*2.4 past it.
      const bigY = legendBandY(fs * (4.8 + moreEm[0]));
      const room = cfg.width - lx - 2;
      const { pct } = legendEntries[0];
      // Set smaller on a narrow chart, whose legend is cut to its share of the frame: the number is what the chart says.
      const pctFs = Math.min(fs * BIG_PCT, (fs * BIG_PCT * room) / (textWidth(pct, fs * BIG_PCT, true) || 1));
      nodes.push({
        kind: "text",
        x: lx,
        y: bigY,
        w: room,
        h: fs * 3.2,
        text: pct,
        fontSize: pctFs,
        bold: true,
        color: inkOnCanvas(legendEntries[0].color, style.background, style.text),
        align: "left",
        valign: "middle",
        name: "waffle-big-pct",
      });
      nodes.push({
        kind: "text",
        x: lx,
        y: bigY + fs * 3.3,
        w: cfg.width - lx - 2,
        h: fs * (1.5 + moreEm[0]),
        text: legendEntries[0].name,
        fontSize: fs,
        color: style.mutedText,
        align: "left",
        valign: "middle",
        name: "legend-label-0",
      });
    } else {
      const ly = legendBandY(fs * legendBlockEm);
      let y = ly;
      legendEntries.forEach((e, c) => {
        const rowH = fs * (1.7 + moreEm[c]);
        nodes.push({
          kind: "rect",
          x: lx,
          y: y + rowH / 2 - fs * 0.45,
          w: fs * 0.9,
          h: fs * 0.9,
          fill: e.color,
          name: `legend-chip-${c}`,
        });
        const rowW = cfg.width - lx - fs * 1.3 - 2;
        nodes.push({
          kind: "text",
          x: lx + fs * 1.3,
          y,
          w: rowW,
          h: rowH,
          // Trimmed: a category whose value is unknown has no percentage, and the separator alone would read as a
          // truncated number. Cut in the NAME, so the percentage stays.
          text: ellipsizeName(e.name, e.pct, fs, false, rowW, "value"),
          fontSize: fs,
          color: style.text,
          align: "left",
          valign: "middle",
          name: `legend-label-${c}`,
        });
        y += rowH;
      });
    }
  }

  return {
    nodes,
    anchors: {
      categoryX: data.categories.map(() => gx + gridSize / 2),
      categoryWidth: data.categories.map(() => gridSize),
      columnTop: data.categories.map(() => gy),
      columnValue: values,
      baselineY: gy + gridSize,
      plot: { x: gx, y: gy, w: gridSize, h: gridSize },
    },
  };
}
