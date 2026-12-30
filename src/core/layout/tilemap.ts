import type { ChartConfig, ChartStyle, Decorations, NumberFormat } from "../types";
import { contrastInk, textWidth, type SceneNode } from "../scene";
import { clipToWidth } from "../elements";
import { formatNumber, resolveFormat } from "../format";
import { maxOf, minOf, pushAll } from "../agg";
import { lerpColor, noDataFill, sequentialScale, flatOver } from "../color";
import { DEFAULT_DECOR, resolveStyle, seriesColor } from "../style";
import { resolveTileLayout, tileCategories, tileCode, type TileLayout } from "./tilemap-layouts";
import {
  titleInkBottom,
  bandFontSize,
  fitPlot,
  footnoteH,
  legendRowCount,
  legendWrapWalk,
  MIN_LABEL_FS,
  titleHeight,
  titleNode,
} from "./frame";
import type { LayoutResult } from "./column";

/**
 * What the legend below the grid actually occupies, in font sizes: it starts `fs * 0.5` under the grid, the swatch
 * strip is `fs * 0.9`, and the min/max labels sit at `fs * 0.95` below the strip's top in a box `fs * 1.2` tall, so the
 * last ink is `fs * 2.65` under the grid. The reservation and the clamp that keeps the legend inside the frame are
 * both stated in terms of this; the reservation carries an extra gutter of slack that a clamp written against the
 * reservation would spend.
 */
const LEGEND_INK = 2.65;

/** Where a glyph legend that cannot wrap from the grid's left edge starts instead (the footnote's own margin). */
const LEGEND_MARGIN = 2;

/**
 * The smallest tile, in font sizes, that still draws its mini-bars. A glyph tile's fill is a faint backdrop, so without
 * them the grid would show no data: a chart too small for the bars is drawn as the plain map of its first series.
 * The draw and the legend's row reservation both ask.
 */
const GLYPH_MIN_TILE = 2;

/**
 * The glyph-mode series key: one colour chip and one name per series, laid out by `legendWrapWalk`, the walk that
 * reserved its rows, so the drawer and the reserver count the same ones.
 */
function glyphLegendNodes(
  series: { name: string; color?: string }[],
  style: ChartStyle,
  fs: number,
  startX: number,
  maxX: number,
  top: number,
  rowPitch: number,
): SceneNode[] {
  const chip = fs * 0.7;
  const slots = legendWrapWalk(
    series.map((s) => s.name),
    fs,
    startX,
    maxX,
  );
  const out: SceneNode[] = [];
  series.forEach((s, si) => {
    const { x: lx, row } = slots[si];
    const y = top + row * rowPitch;
    out.push(
      {
        kind: "rect",
        x: lx,
        y: y + fs * 0.6,
        w: chip,
        h: chip,
        fill: seriesColor(style, si, s.color),
        name: `legend-chip-${si}`,
      },
      {
        kind: "text",
        x: lx + chip + 3,
        y: y + fs * 0.3,
        w: textWidth(s.name, fs) + 6,
        h: fs * 1.4,
        text: s.name,
        fontSize: fs * 0.85,
        color: style.text,
        align: "left",
        valign: "middle",
        name: `legend-${si}`,
      },
    );
  });
  return out;
}

/**
 * A hex tile's width and height as a fraction of its grid cell: √3/2, the width of the regular hexagon the whole hex
 * grid (the `cols + 0.5` width, the 0.87·tile row step, the half-cell odd-row shift) is fitted around. At the cell's
 * full `tile` the flat top and bottom would reach the neighbouring row, since odd rows sit only half a cell over, so
 * the size has to follow.
 */
const HEX_W = Math.sqrt(3) / 2;

/** What the tiles are coloured by: the first series' value per region, and the sequential scale over them. */
interface TileScale {
  /** Value per region code (uppercased), from the first series. */
  values: Map<string, number>;
  vals: number[];
  min: number;
  max: number;
  base: string;
  fill: (v: number) => string;
  fmt: NumberFormat;
  /** Per-region fill overrides (uppercased code), from the first series' `colors`. */
  cellColors: Map<string, string>;
}

function tileScale(cfg: ChartConfig, style: ChartStyle, bars: boolean): TileScale {
  const { data } = cfg;
  const values = new Map<string, number>();
  const cellColors = new Map<string, string>();
  // Of a region given twice, the row `tileCategories` names: its number and its colour.
  for (const c of tileCategories(cfg, bars) ?? []) {
    const code = tileCode(data.categories[c]);
    const v = data.series[0]?.values[c];
    const col = data.series[0]?.colors?.[c];
    if (v != null) values.set(code, v);
    if (col) cellColors.set(code, col);
  }
  const vals = [...values.values()];
  const min = minOf(vals);
  const max = maxOf(vals);
  const base = seriesColor(style, 0, data.series[0]?.color);
  // Constant data: a flat mid-tone beats a zero-width ramp.
  const fill =
    min === max
      ? () => lerpColor(style.background, flatOver(base, style.background), 0.5)
      : sequentialScale(min, max, base, style.background);
  return { values, vals, min, max, base, fill, fmt: resolveFormat(vals, cfg.numberFormat), cellColors };
}

/** Mini-glyph mode: each region carries a series of values (one bar each), on one scale that spans zero. */
interface GlyphData {
  seriesVals: Map<string, (number | null)[]>;
  /** One fill per series, the one its legend chip carries. */
  colors: string[];
  min: number;
  span: number;
}

function glyphData(cfg: ChartConfig, style: ChartStyle): GlyphData {
  const { data } = cfg;
  const seriesVals = new Map<string, (number | null)[]>();
  // Of a region given twice the row `tileCategories` names, as on the plain map.
  for (const c of tileCategories(cfg, true) ?? [])
    seriesVals.set(
      tileCode(data.categories[c]),
      data.series.map((s) => s.values[c] ?? null),
    );
  const glyphVals = [...seriesVals.values()].flat().filter((v): v is number => v != null);
  // Floored at 0, not 1: a floor of 1 in data units made a map of shares (0.05-0.4) draw its tallest mini-bar short.
  // The all-zero guard is the span's `|| 1` below, where it divides.
  const max = maxOf(glyphVals, 0);
  // The mini-bar scale spans zero: a negative value draws BELOW the tile's zero line instead of clamping to zero
  // height. All-positive data keeps min = 0.
  const min = Math.min(0, minOf(glyphVals, 0));
  return { seriesVals, colors: data.series.map((s, si) => seriesColor(style, si, s.color)), min, span: max - min || 1 };
}

/** Where the tiles and the legend under them sit. */
interface TileGrid {
  hex: boolean;
  tile: number;
  gutter: number;
  /** Left edge and top edge of the grid, and its width. */
  x0: number;
  y0: number;
  gridW: number;
  /** Where the legend hangs from, and whether that is clear of the title. */
  legendTop: number;
  legendClearOfTitle: boolean;
  /** Rows the glyph legend wraps to (0 = dropped), and the pitch of each. */
  glyphLegendRows: number;
  /** The font of that legend. */
  keyFs: number;
  rowPitch: number;
  legendNames: string[];
}

/**
 * Fits uniform square (or hex) tiles into the plot area, reserving the legend
 * under them.
 */
function tileGrid(
  cfg: ChartConfig,
  style: ChartStyle,
  decor: Decorations,
  layout: TileLayout,
  hex: boolean,
  glyph: boolean,
  hasValues: boolean,
): TileGrid {
  const { data } = cfg;
  const fs = style.fontSize;
  const titleH = titleHeight(cfg, style);
  const cols = maxOf(Object.values(layout).map(([c]) => c)) + 1;
  const rows = maxOf(Object.values(layout).map(([, r]) => r)) + 1;
  const gutter = 2.5;
  // The reservation is the legend's own ink (see LEGEND_INK) plus one gutter of slack, because `rowsBottom` adds a
  // gutter per row where the height budget pays for the gaps BETWEEN rows, one gutter more than it is given; without
  // the slack the min and max labels lose their descenders to the frame.
  const oneRowLegendH = hasValues ? LEGEND_INK * fs + gutter : fs * 0.5;
  const availW = cfg.width - 4;
  // The tile that fits once `legendH` is taken off the height. Hex tiles nest: rows step ~0.87·tile and odd rows shift
  // half a column, so the footprint needs an extra half column of width and less height. Floored at 1pt, so a tiny
  // frame still gets a tile: a small tile is legible as a SHAPE, and one drawn outside the frame is not there at all.
  const fitTile = (legendH: number) => {
    const availH = cfg.height - titleH - legendH - footnoteH(cfg, style, decor) - 4;
    const want = hex
      ? Math.min((availW - (cols - 1) * gutter) / (cols + 0.5), availH / ((rows - 1) * 0.87 + 1))
      : Math.min((availW - (cols - 1) * gutter) / cols, (availH - (rows - 1) * gutter) / rows);
    return Math.max(1, want);
  };
  /**
   * The glyph legend WRAPS, and the rows it needs are reserved before the grid is fitted, by the same walk
   * (`legendWrapWalk`) the drawer uses. They are counted from the left MARGIN, the most room the legend can have,
   * because the grid's left edge depends on the tile; the draw hangs the legend from the grid when that costs no more
   * rows. Each row past the first costs one `legendRow` pitch (`fs * 1.6`) on top of the band every tilemap reserves.
   * Rows are taken only while the tile still reaches `GLYPH_MIN_TILE`; past that the key is DROPPED, because a key
   * that costs the grid its bars names nothing.
   */
  const legendNames = glyph && decor.seriesLabels ? data.series.map((s) => s.name) : [];
  const keyAt = (size: number) => {
    const n = legendRowCount(legendNames, size, LEGEND_MARGIN, cfg.width - 4);
    const fits = fitTile(oneRowLegendH + Math.max(0, n - 1) * size * 1.6) >= fs * GLYPH_MIN_TILE;
    return { size, n: fits ? n : 0 };
  };
  // A key too tall for the room is drawn smaller, down to 5.5pt, before the bars are left without one.
  const keySizes = [1, 0.9, 0.8, 0.7, 0.6].map((k) => fs * k).filter((size) => size === fs || size * 0.85 >= 5.5);
  const { size: keyFs, n: glyphLegendRows } = keySizes.map(keyAt).find((key) => key.n > 0) ?? { size: fs, n: 0 };
  const rowPitch = keyFs * 1.6;
  const extraLegendH = Math.max(0, glyphLegendRows - 1) * rowPitch;
  const legendH = oneRowLegendH + extraLegendH;
  const tile = fitTile(legendH);
  const gridW = (hex ? cols + 0.5 : cols) * tile + (cols - 1) * gutter;
  const x0 = (cfg.width - gridW) / 2;
  // The grid's own height, and a top edge that keeps it on the canvas: pushed up rather than shrunk further, since a
  // tile over the title is still a tile and one off the chart is not there.
  const gridH = hex ? (rows - 1) * tile * 0.87 + tile : rows * (tile + gutter);
  const y0 = Math.max(0, Math.min(titleH + 2, cfg.height - gridH));
  const rowsBottom = y0 + gridH;
  /**
   * Where the legend hangs from: the bottom of the grid, or the last position its own reserved band still fits at,
   * whichever is higher, so a grid that overruns its budget cannot drag the legend off the frame.
   */
  const legendTop = Math.max(
    0,
    Math.min(rowsBottom, cfg.height - LEGEND_INK * fs - extraLegendH - footnoteH(cfg, style, decor)),
  );
  /**
   * …and only where that position is clear of the TITLE: on a short frame the only position left on the canvas can be
   * inside the title's band. Where there is no room for both, the key is the one that goes.
   */
  const legendClearOfTitle = legendTop >= titleInkBottom(cfg, style);
  return {
    hex,
    tile,
    gutter,
    x0,
    y0,
    gridW,
    legendTop,
    legendClearOfTitle,
    glyphLegendRows,
    keyFs,
    rowPitch,
    legendNames,
  };
}

/**
 * One tile and what it carries: its fill, the mini bars in glyph mode, the region
 * code and (when it fits) the value.
 */
function tileNodes(
  code: string,
  [col, row]: [number, number],
  style: ChartStyle,
  decor: Decorations,
  grid: TileGrid,
  scale: TileScale,
  glyph: GlyphData | null,
): SceneNode[] {
  const fs = style.fontSize;
  const { hex, tile, gutter, x0, y0 } = grid;
  const { vals, fill, fmt, base } = scale;
  const nodes: SceneNode[] = [];
  const v = scale.values.get(code);
  // In glyph mode the tile is a faint backdrop for the bars; otherwise it
  // carries the value color.
  const tileFill = glyph
    ? lerpColor(style.background, flatOver(base, style.background), 0.1)
    : scale.cellColors.has(code)
      ? (scale.cellColors.get(code) as string)
      : v == null || !vals.length
        ? noDataFill(style.background)
        : fill(v);
  const x = x0 + col * (tile + gutter) + (hex && row % 2 === 1 ? (tile + gutter) / 2 : 0);
  const y = hex ? y0 + row * tile * 0.87 : y0 + row * (tile + gutter);
  if (hex) {
    // A SYMBOL, not a polygon: Office.js has no freeform fill, so a PolygonNode degrades to its stroked outline, and a
    // choropleth says what it says through FILL. A SymbolNode names a native preset the host fills itself. The cost is
    // the tile's flat top: PowerPoint's `hexagon` preset points left and right, and turning it needs `Shape.rotation`
    // (API 1.10, absent from most desktop builds). It also costs one shape a tile instead of six.
    nodes.push({
      kind: "symbol",
      shape: "hexagon",
      cx: x + tile / 2,
      cy: y + tile / 2,
      // HALF-WIDTH, not half-cell: see HEX_W. `size` is half a SQUARE box side
      // and the preset spans it corner to corner.
      size: (tile * HEX_W) / 2,
      fill: tileFill,
      name: `tile-${code}`,
    });
  } else {
    nodes.push({ kind: "rect", x, y, w: tile, h: tile, fill: tileFill, name: `tile-${code}` });
  }
  const ink = contrastInk(tileFill, style.background);
  // A tile's code is bounded by the TILE: a grid squeezed onto a sliver gives tiles of a point or two, so the code is
  // dropped rather than drawn below a readable size.
  const glyphCodeFs = glyph ? bandFontSize(fs * 0.85, tile, 1 / 0.3) : 0;
  // Mini bar glyph: one bar per series, from the region's row of values.
  if (glyph) {
    const svals = glyph.seriesVals.get(code);
    if (svals && tile >= fs * GLYPH_MIN_TILE) {
      const nb = svals.length;
      // A hexagon narrows towards its foot: its bars stand a little higher, and as wide as it is there.
      const span = tile * (hex ? 0.6 : 0.78);
      const bw = span / nb;
      const bx0 = x + (tile - span) / 2;
      const bBase = y + tile * (hex ? 0.79 : 0.86);
      // The tallest bar, which every such map has, ends just under the region's code.
      const codeFoot = glyphCodeFs > 0 ? y + tile * 0.06 + fs * 0.6 + glyphCodeFs * 0.36 : y;
      const bMax = Math.min(tile * 0.42, bBase - codeFoot - 1);
      const zeroY = bBase + (glyph.min / glyph.span) * bMax;
      svals.forEach((sv, si) => {
        if (sv == null) return;
        const vy = bBase - ((sv - glyph.min) / glyph.span) * bMax;
        nodes.push({
          kind: "rect",
          x: bx0 + si * bw,
          y: Math.min(vy, zeroY),
          w: Math.max(1, bw - 0.5),
          h: Math.abs(vy - zeroY),
          fill: glyph.colors[si],
          name: `glyph-${code}-${si}`,
        });
      });
    }
    if (glyphCodeFs > 0)
      nodes.push({
        kind: "text",
        x,
        y: y + tile * 0.06,
        w: tile,
        h: fs * 1.2,
        text: code,
        fontSize: glyphCodeFs,
        bold: true,
        color: ink,
        align: "center",
        valign: "middle",
        name: `tile-code-${code}`,
      });
    return nodes;
  }
  const showValue =
    v != null && decor.segmentLabels && tile >= fs * 2.6 && textWidth(formatNumber(v, fmt), fs * 0.8) <= tile - 2;
  const codeFs = bandFontSize(fs, tile, 1 / 0.34);
  if (codeFs > 0)
    nodes.push({
      kind: "text",
      x,
      y: showValue ? y + tile / 2 - fs * 1.25 : y,
      w: tile,
      h: showValue ? fs * 1.3 : tile,
      text: code,
      fontSize: codeFs,
      bold: true,
      color: ink,
      align: "center",
      valign: "middle",
      name: `tile-code-${code}`,
    });
  if (showValue) {
    nodes.push({
      kind: "text",
      x,
      y: y + tile / 2,
      w: tile,
      h: fs * 1.2,
      text: formatNumber(v, fmt),
      fontSize: fs * 0.8,
      color: ink,
      align: "center",
      valign: "top",
      name: `tile-value-${code}`,
    });
  }
  return nodes;
}

/** The legend of data that is all one value: one swatch and its number, and the "no data" key when a cell is blank. */
export function constantLegendNodes(
  cfg: ChartConfig,
  style: ChartStyle,
  scale: { all: number[]; min: number; colorOf: (v: number) => string; fmt: NumberFormat },
  x: number,
  ly: number,
  foot: number,
  blanks: boolean,
): SceneNode[] {
  const fs = style.fontSize;
  const { all, min, colorOf, fmt } = scale;
  const nodes: SceneNode[] = [];
  const swatchFs = bandFontSize(fs * 0.9, cfg.height - foot - ly, 1.35);
  const text = all.length ? formatNumber(min, fmt) : "no data";
  const fill = all.length ? colorOf(min) : noDataFill(style.background);
  if (swatchFs > 0)
    nodes.push(
      { kind: "rect", x: x, y: ly, w: fs * 1.6, h: fs * 0.9, fill, name: "legend-swatch" },
      {
        kind: "text",
        x: x + fs * 1.9,
        y: ly - fs * 0.25,
        w: fs * 8,
        h: fs * 1.4,
        text,
        fontSize: swatchFs,
        color: style.mutedText,
        align: "left",
        valign: "middle",
        name: "legend-min",
      },
    );
  // With no value at all the caption already says "no data".
  if (swatchFs > 0 && blanks && all.length)
    pushAll(nodes, noDataKeyNodes(cfg, style, x, fs * 1.9 + textWidth(text, swatchFs), ly));
  return nodes;
}

/**
 * The "no data" key: a swatch and a caption, and BOTH have to fit to the right of the gradient bar. The caption
 * shrinks to the room it has, and where that cannot carry a readable one the PAIR is dropped: a swatch with no
 * caption says nothing, and even an empty text box has an origin that can sit outside the chart.
 */
export function noDataKeyNodes(cfg: ChartConfig, style: ChartStyle, x0: number, lw: number, ly: number): SceneNode[] {
  const fs = style.fontSize;
  const swatchX = x0 + lw + fs;
  const textX = x0 + lw + fs * 2.1;
  const room = cfg.width - textX - 2;
  const capFs = (() => {
    const base = fs * 0.85;
    const w = textWidth("no data", base);
    if (!(w > 0)) return base;
    const f = Math.min(base, base * (room / w));
    return f >= MIN_LABEL_FS ? f : 0;
  })();
  if (!(capFs > 0 && swatchX + fs * 0.9 <= cfg.width)) return [];
  return [
    {
      kind: "rect",
      x: swatchX,
      y: ly,
      w: fs * 0.9,
      h: fs * 0.9,
      fill: noDataFill(style.background),
      name: "legend-nodata",
    },
    {
      kind: "text",
      x: textX,
      y: ly - fs * 0.2,
      // Bounded by the room left to the right of the swatch; where the flat `fs * 6` box fits it is still the flat box.
      w: Math.min(fs * 6, room),
      h: fs * 1.3,
      text: clipToWidth("no data", capFs, Math.min(fs * 6, room)),
      fontSize: capFs,
      color: style.mutedText,
      align: "left",
      valign: "middle",
      name: "legend-nodata-label",
    },
  ];
}

/** The value gradient with its two end labels, and the "no data" key when some region has none. */
function gradientLegendNodes(
  cfg: ChartConfig,
  style: ChartStyle,
  grid: TileGrid,
  scale: TileScale,
  nRegions: number,
): SceneNode[] {
  const fs = style.fontSize;
  const { x0, gridW } = grid;
  const { min, max, fill, fmt } = scale;
  const nodes: SceneNode[] = [];
  const ly = grid.legendTop + fs * 0.5;
  const lw = Math.min(gridW * 0.5, fs * 12);
  const steps = 24;
  for (let i = 0; i < steps; i++) {
    const v = min + ((max - min) * i) / (steps - 1);
    nodes.push({
      kind: "rect",
      x: x0 + (lw / steps) * i,
      y: ly,
      w: lw / steps + 0.5,
      h: fs * 0.9,
      fill: fill(v),
      name: `legend-step-${i}`,
    });
  }
  // The two ends of the scale each own HALF the bar, so their ink meets in the middle once a number is wider than
  // `lw / 2`. Shrink both together to the room they have, and drop the PAIR when that would be illegible: a bar
  // labelled at one end says the wrong thing.
  const endText = [formatNumber(min, fmt), formatNumber(max, fmt)];
  const endFs = (() => {
    const base = fs * 0.85;
    const widest = maxOf(endText.map((t) => textWidth(t, base)));
    if (!(widest > 0)) return base;
    const f = Math.min(base, base * (lw / 2 / widest));
    return f >= MIN_LABEL_FS ? f : 0;
  })();
  if (endFs > 0)
    nodes.push(
      {
        kind: "text",
        x: x0,
        y: ly + fs * 0.95,
        w: lw / 2,
        h: fs * 1.2,
        text: endText[0],
        fontSize: endFs,
        color: style.mutedText,
        align: "left",
        valign: "top",
        name: "legend-min",
      },
      {
        kind: "text",
        x: x0 + lw / 2,
        y: ly + fs * 0.95,
        w: lw / 2,
        h: fs * 1.2,
        text: endText[1],
        fontSize: endFs,
        color: style.mutedText,
        align: "right",
        valign: "top",
        name: "legend-max",
      },
    );
  if (scale.values.size < nRegions) pushAll(nodes, noDataKeyNodes(cfg, style, x0, lw, ly));
  return nodes;
}

/**
 * Whether the map draws a bar per series in each tile. Asked for, with two series or more, AND with tiles big enough to hold them:
 * a map too small for bars draws the first series as a plain map, and every reader of which series are drawn has to hear that.
 */
export function tilemapDrawsBars(
  cfg: ChartConfig,
  style: ChartStyle = resolveStyle(cfg.style),
  decor: Decorations = { ...DEFAULT_DECOR, ...cfg.decorations },
): boolean {
  if (cfg.tilemap?.glyph !== "bars" || !(cfg.data?.series?.length > 1) || !Array.isArray(cfg.data.categories))
    return false;
  const layout = resolveTileLayout(cfg.map, cfg.data.categories);
  if (!layout) return false;
  const grid = tileGrid(cfg, style, decor, layout, cfg.tilemap.shape === "hex", true, true);
  return grid.tile >= style.fontSize * GLYPH_MIN_TILE;
}

/** The regions a tile map is given more than once: a tile has room for one value, so the others are not drawn. */
export function tilemapRepeated(cfg: ChartConfig): string[] {
  const drawn = cfg.kind === "tilemap" ? tileCategories(cfg, tilemapDrawsBars(cfg)) : undefined;
  if (!drawn) return [];
  const times = new Map<string, number>();
  const codes = cfg.data.categories.map((c) => tileCode(String(c)));
  for (const code of codes) times.set(code, (times.get(code) ?? 0) + 1);
  return drawn.map((i) => codes[i]).filter((code) => times.get(code)! > 1);
}

/**
 * Tile-grid cartogram ("map chart"): every region is a uniform square, so
 * geography stays recognizable without area distortion — and it renders as
 * native shapes everywhere (no freeform paths needed). Categories are region
 * codes (US postal / ISO-2 / world macro-regions); the single series' values
 * color the tiles on a sequential scale. Regions in the layout without data
 * render as gray "no data" tiles.
 */
export function layoutTilemap(cfg: ChartConfig, style: ChartStyle, decor: Decorations): LayoutResult {
  const { data } = cfg;
  const fs = style.fontSize;
  const layout = resolveTileLayout(cfg.map, data.categories);

  const nodes: SceneNode[] = [];
  const titleH = titleHeight(cfg, style);
  const titleN = titleNode(cfg, style);
  if (titleN) nodes.push(titleN);

  const empty: LayoutResult = {
    nodes,
    anchors: {
      categoryX: data.categories.map(() => cfg.width / 2),
      categoryWidth: data.categories.map(() => 10),
      columnTop: data.categories.map(() => titleH),
      columnValue: data.categories.map((_, c) => data.series[0]?.values[c] ?? 0),
      baselineY: cfg.height,
      // Fitted because the decorations read this rect, and a frame shorter than its title would give a negative height.
      plot: fitPlot(cfg, { x: 0, y: titleH, w: cfg.width, h: cfg.height - titleH }),
    },
  };
  if (!layout) {
    nodes.push({
      kind: "text",
      x: 0,
      y: titleH + fs,
      w: cfg.width,
      h: fs * 1.5,
      text: "Too few codes are on one map. Set map: us, eu, europe, world",
      fontSize: fs,
      color: style.mutedText,
      align: "center",
      valign: "middle",
      name: "tilemap-error",
    });
    return empty;
  }

  const topts = cfg.tilemap ?? {};
  const hex = topts.shape === "hex";
  const glyph = tilemapDrawsBars(cfg, style, decor) ? glyphData(cfg, style) : null;
  const scale = tileScale(cfg, style, !!glyph);
  const grid = tileGrid(cfg, style, decor, layout, hex, !!glyph, !!glyph || scale.vals.length > 0);

  for (const [code, pos] of Object.entries(layout))
    pushAll(nodes, tileNodes(code, pos, style, decor, grid, scale, glyph));

  // Glyph mode: a series legend instead of the value gradient.
  if (glyph && decor.seriesLabels && grid.glyphLegendRows > 0 && grid.legendClearOfTitle) {
    // Hung from the grid's left edge, where it has always been, whenever that
    // costs no more rows than were reserved; from the margin otherwise.
    const fromGrid = legendRowCount(grid.legendNames, grid.keyFs, grid.x0, cfg.width - 4) <= grid.glyphLegendRows;
    pushAll(
      nodes,
      glyphLegendNodes(
        data.series,
        style,
        grid.keyFs,
        fromGrid ? grid.x0 : LEGEND_MARGIN,
        cfg.width - 4,
        grid.legendTop,
        grid.rowPitch,
      ),
    );
  }
  // Gradient legend + "no data" swatch.
  if (!glyph && scale.vals.length && grid.legendClearOfTitle) {
    const nRegions = Object.keys(layout).length;
    if (scale.min !== scale.max) pushAll(nodes, gradientLegendNodes(cfg, style, grid, scale, nRegions));
    // Constant data has no gradient to draw: a swatch and its number, as the heatmap draws, on the line the gradient
    // would have been on.
    else {
      const { vals: all, min, fill: colorOf, fmt } = scale;
      const ly = grid.legendTop + style.fontSize * 0.5;
      const blanks = scale.values.size < nRegions;
      pushAll(nodes, constantLegendNodes(cfg, style, { all, min, colorOf, fmt }, grid.x0, ly, 0, blanks));
    }
  }

  return {
    ...empty,
    nodes,
  };
}
