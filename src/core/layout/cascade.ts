import type { ChartConfig, ChartStyle, Decorations, NumberFormat } from "../types";
import { contrastInk, ellipsizeName, textWidth, type SceneNode } from "../scene";
import { clipToWidth } from "../elements";
import { formatNumber, formatPercent, resolveFormat, shareDecimals } from "../format";
import { MIN_LABEL_FS, titleInkBottom, firstSeriesValues, fitPlot, footnoteH, titleHeight, titleNode } from "./frame";
import type { LayoutResult } from "./column";
import { seriesColor } from "../style";
import { maxOf, pushAll } from "../agg";

/** What every stage of a cascade is drawn against. */
interface CascadeDraw {
  cfg: ChartConfig;
  style: ChartStyle;
  fs: number;
  plot: { x: number; y: number; w: number; h: number };
  /** The size of every stage's numbers, and of every stage's name: smaller than `fs` where the bars are too narrow for it. */
  numberFs: number;
  nameFs: number;
  /** One stage's slot and the bar width inside it. */
  slotW: number;
  barW: number;
  /** A volume's height on the one scale every bar shares. */
  toH: (v: number) => number;
  fmt: NumberFormat;
  /** `decorations.segmentLabels`: the in-bar value and share, and the remainder captions. */
  segmentLabels: boolean;
  /** `decorations.categoryAxis`: the stage names. */
  categoryAxis: boolean;
}

/** Spanning group header bands over consecutive same-group stages. */
function groupHeaderNodes(d: CascadeDraw, groups: string[], titleH: number): SceneNode[] {
  const { style, fs, plot, slotW, barW } = d;
  const n = groups.length;
  const nodes: SceneNode[] = [];
  let start = 0;
  for (let c = 1; c <= n; c++) {
    if (c === n || groups[c] !== groups[start]) {
      if (groups[start]) {
        const x1 = plot.x + slotW * start + (slotW - barW) / 2;
        const x2 = plot.x + slotW * (c - 1) + (slotW + barW) / 2;
        nodes.push(
          { kind: "rect", x: x1, y: titleH, w: x2 - x1, h: fs * 1.5, fill: style.neutral, name: `group-${start}` },
          {
            kind: "text",
            x: x1,
            y: titleH,
            w: x2 - x1,
            h: fs * 1.5,
            // Centred in its band, so a header wider than the stages it spans
            // spilled out of both ends of the chart — 50pt on a 120pt-wide
            // cascade. Clipped to the band it names; a header that fits is
            // untouched.
            text: clipToWidth(groups[start], fs, x2 - x1, true),
            fontSize: fs,
            bold: true,
            color: contrastInk(style.neutral),
            align: "center",
            valign: "middle",
            name: `group-label-${start}`,
          },
        );
      }
      start = c;
    }
  }
  return nodes;
}

/**
 * What a bar too short for its three lines says: its number, on two lines under the name or on one in the middle, as much of it
 * as fits `room`. Undefined when not even the value does.
 */
function shortStageRows(
  d: CascadeDraw,
  name: string,
  value: string,
  share: string | undefined,
  room: number,
  h: number,
): string[] | undefined {
  const fs = Math.min(d.numberFs, d.nameFs);
  const number = share ? `${value} ${share}` : value;
  const two = h >= fs * 2.8 && d.categoryAxis ? [number, value] : [];
  const one = h >= fs * 1.3 ? [...(d.categoryAxis ? [`${name} ${number}`, `${name} ${value}`] : [number]), value] : [];
  const fits = (text: string) => textWidth(text, fs) <= room;
  const under = two.find(fits);
  const alone = under ?? one.find(fits);
  return under ? [name, under] : alone ? [alone] : undefined;
}

/** A stage's share of the one before it, as the bar prints it. */
const shareText = (cfg: ChartConfig, pct: number): string =>
  `(${formatPercent(pct, shareDecimals(pct, 1), false, cfg.numberFormat?.locale)})`;

/** Whether stage `c` and the one before it are both counts a share can be taken of. */
const isKnown = (raw: readonly (number | null)[], c: number): boolean =>
  raw[c] !== null && raw[c - 1] !== null && raw[c]! >= 0 && raw[c - 1]! >= 0;

/** Stage `c`'s share of the one before it, or null where there is none to print. */
const shareOf = (raw: readonly (number | null)[], values: readonly number[], c: number): number | null =>
  c > 0 && isKnown(raw, c) && values[c - 1] > 0 ? values[c] / values[c - 1] : null;

/** The largest size from `from` down to `floor` at which every text fits `room`; `floor` where none does. */
function sizeForAll(texts: string[], room: number, from: number, floor: number, bold: boolean): number {
  if (!(from > floor)) return from;
  // Halved, not walked half a point at a time: from 400pt over 4,096 stages the walk took ten seconds.
  const size = (step: number) => Math.max(floor, from - step * 0.5);
  let [lo, hi] = [0, Math.ceil((from - floor) * 2)];
  while (lo < hi) {
    const mid = (lo + hi) >> 1;
    const fs = size(mid);
    if (texts.some((x) => textWidth(x, bold ? fs * 1.05 : fs, bold) > room)) lo = mid + 1;
    else hi = mid;
  }
  return size(lo);
}

/** Stage names are set up to a quarter smaller where that shows all of them whole; else the long ones are cut at full size. */
function stageNameSize(stages: string[], room: number, fs: number): number {
  const size = sizeForAll(stages, room, fs, fs * 0.75, false);
  return stages.every((x) => textWidth(x, size) <= room) ? size : fs;
}

/**
 * Stage `c`'s bar at `x`, `h` tall, with its in-bar text: the stage name near the top,
 * the value and the share of the previous stage (`pct`) centred.
 */
function stageNodes(d: CascadeDraw, c: number, stage: string, v: number, x: number, h: number, pct: number | null) {
  const { style, fs, plot, barW, fmt, numberFs, nameFs } = d;
  const fill = seriesColor(style, c, d.cfg.data.series[0]?.colors?.[c]);
  const ink = contrastInk(fill);
  const nodes: SceneNode[] = [{ kind: "rect", x, y: plot.y, w: barW, h, fill, name: `stage-${c}` }];
  const lines = [
    { text: stage, y: plot.y + h * 0.18, bold: false, size: nameFs },
    { text: formatNumber(v, fmt), y: plot.y + h * 0.5 - fs * 0.75, bold: true, size: numberFs * 1.05 },
    ...(pct != null
      ? [
          {
            text: shareText(d.cfg, pct),
            y: plot.y + h * 0.5 + fs * 0.7,
            bold: false,
            size: numberFs,
          },
        ]
      : []),
  ];
  // The bar-height guard below is a cheap pre-filter and is NOT the test that
  // matters: the lines sit at FRACTIONS of the bar's height, so the gap between
  // them shrinks with the bar while their ink does not. A bar could clear the
  // height guard and still stack its own name on its own value — four such
  // pairs at the DEFAULT font on a 200x150 cascade. So the real check is the
  // gap each line leaves the last one, measured rather than inferred.
  let lastCentre = -Infinity;
  const roomy = h >= fs * (2.2 + (lines.length - 1) * 1.4) && h * 0.32 >= fs * 1.86;
  const [name, value, share] = lines.map((l) => l.text);
  const rows = d.segmentLabels && !roomy ? shortStageRows(d, name, value, share, barW - 4, h) : undefined;
  if (rows) {
    const size = Math.min(numberFs, nameFs);
    const rowH = fs * 1.3;
    const top = plot.y + (h - rowH * rows.length) / 2;
    // Line 0 is the one with the stage's name, as below.
    const first = d.categoryAxis && rows[0].startsWith(name) ? 0 : 1;
    for (const [row, text] of rows.entries()) {
      const i = first + row;
      nodes.push({
        kind: "text",
        x: x + 2,
        y: top + row * rowH,
        w: barW - 4,
        h: rowH,
        text: clipToWidth(text, size, barW - 4),
        fontSize: size,
        color: ink,
        align: "center",
        valign: "middle",
        name: `stage-label-${c}-${i}`,
      });
    }
    return nodes;
  }
  for (const [i, line] of lines.entries()) {
    // Line 0 is the stage NAME; the value and the share are the segment labels.
    if (i > 0 && !d.segmentLabels) break;
    if (i === 0 && !d.categoryAxis) continue;
    if (h < fs * (2.2 + i * 1.4)) break; // bar too short for more lines
    // A number that does not fit at the smallest size is left out, not cut.
    if (i > 0 && textWidth(line.text, line.size, line.bold) > barW - 4) continue;
    // Both are centred in a `fs * 1.4` box, so their centres carry the spacing.
    const centre = line.y + fs * 0.7;
    if (centre - lastCentre < line.size * 1.05) break;
    lastCentre = centre;
    nodes.push({
      kind: "text",
      x: x + 2,
      y: line.y,
      w: barW - 4,
      h: fs * 1.4,
      // Centred in the bar, so a stage name wider than its own bar spills out
      // of both sides — off the left of the chart for the first stage, 21pt on
      // a 120pt-wide cascade. Clipped to the bar it labels.
      text: clipToWidth(line.text, line.size, barW - 4, line.bold),
      fontSize: line.size,
      bold: line.bold,
      color: ink,
      align: "center",
      valign: "middle",
      name: `stage-label-${c}-${i}`,
    });
  }
  return nodes;
}

/**
 * A caption under the block ending at `blockBottom`, centred on the bar at `x` — so a
 * caption wider than the block spills equally both ways, off the LEFT of the chart for
 * the first column and off the right for the last (21pt and 62pt on a 120pt-wide
 * cascade). Clipped to what the chart can hold, then the centre nudged by exactly the
 * overflow, which is the same pair of moves the gantt's last tick label uses: a caption
 * that already fits is centred on its block as before.
 */
function captionBelow(
  d: CascadeDraw,
  x: number,
  blockBottom: number,
  text: string,
  name: string,
  numbers = "",
): SceneNode {
  const { cfg, style, fs, barW, slotW } = d;
  const boxW = barW + slotW * 0.09;
  const lf = fs * 0.85;
  // With `numbers`, the caption is what is cut: the value after it stays.
  const room = Math.min(boxW, cfg.width);
  const shown = numbers ? ellipsizeName(`${text}:`, numbers, lf, false, room) : clipToWidth(text, lf, room);
  const half = textWidth(shown, lf) / 2;
  const mid = Math.min(Math.max(x + barW / 2, half), Math.max(half, cfg.width - half));
  return {
    kind: "text",
    x: mid - boxW / 2,
    y: blockBottom + 1,
    w: boxW,
    h: fs * 1.2,
    text: shown,
    fontSize: lf,
    color: style.text,
    align: "center",
    valign: "top",
    name,
  };
}

/**
 * The text of a remainder block, adapted to the room it has: inside it where it fits, the
 * caption just below it where it does not, and nothing at all inside the title's band.
 */
function remainderLabels(
  d: CascadeDraw,
  c: number,
  x: number,
  seg: { y: number; h: number },
  words: { caption: string; value: string; numbers: string },
): SceneNode[] {
  const { cfg, style, fs, barW } = d;
  const { caption } = words;
  // Set smaller before anything goes, and then the share goes: a number cut in half is no number.
  const sizeOf = (text: string) => sizeForAll([text], barW - 4, fs * 0.9, MIN_LABEL_FS, false);
  const fits = (text: string) => textWidth(text, sizeOf(text)) <= barW - 4;
  const numbers = fits(words.numbers) ? words.numbers : words.value;
  const numbersFs = sizeOf(numbers);
  const holds = fits(numbers);
  const oneLine = `${caption}: ${numbers}`;
  const ink = contrastInk(style.neutral);
  const segY = seg.y;
  const segH = seg.h;
  // Labels adapt to the segment — never the other way around, and none of
  // them is drawn inside the TITLE's band.
  //
  // `fitPlot` grows the plot up from its bottom edge when the frame cannot
  // pay for its chrome, and this chart's own comment calls that overlap
  // "ugly and honest" — the bars end up over the title. What is neither is
  // a CAPTION there: at 18pt on a 300x60 frame three of them were drawn
  // across the title, at nearly the title's own size, over hairline blocks
  // a point tall. The blocks stay (they are the data); the words that
  // would be read as the title's do not.
  const fitsOneLine = textWidth(oneLine, fs * 0.9) <= barW - 6;
  const clearOfTitle = segY >= titleInkBottom(cfg, style);
  if (!clearOfTitle) return []; // nothing: the block is inside the title's band
  if (segH >= fs * 2.9 && !fitsOneLine && holds) {
    // Tall enough for two lines: caption over numbers, inside.
    return [
      {
        kind: "text",
        x: x + 2,
        y: segY + segH / 2 - fs * 1.35,
        w: barW - 4,
        h: fs * 1.4,
        text: clipToWidth(caption, fs * 0.9, barW - 4),
        fontSize: fs * 0.9,
        color: ink,
        align: "center",
        valign: "middle",
        name: `drop-label-${c}`,
      },
      {
        kind: "text",
        x: x + 2,
        y: segY + segH / 2,
        w: barW - 4,
        h: fs * 1.4,
        text: clipToWidth(numbers, numbersFs, barW - 4),
        fontSize: numbersFs,
        color: ink,
        align: "center",
        valign: "middle",
        name: `drop-value-${c}`,
      },
    ];
  }
  const inside = (text: string, name: string, size = fs * 0.9): SceneNode => ({
    kind: "text",
    x: x + 2,
    y: segY,
    w: barW - 4,
    h: segH,
    text: clipToWidth(text, size, barW - 4),
    fontSize: size,
    color: ink,
    align: "center",
    valign: "middle",
    name,
  });
  // One comfortable line, inside.
  if (segH >= fs * 1.3 && fitsOneLine) return [inside(oneLine, `drop-label-${c}`)];
  // Room for one line but the caption is long: numbers inside, caption just below the block.
  if (segH >= fs * 1.3 && holds)
    return [inside(numbers, `drop-value-${c}`, numbersFs), captionBelow(d, x, segY + segH, caption, `drop-label-${c}`)];
  // Segment too thin for any text, or too narrow for its number: full label below the block.
  return [captionBelow(d, x, segY + segH, caption, `drop-label-${c}`, numbers)];
}

/**
 * The remainder box of stage `c`: what the previous stage lost at this split, hanging
 * from the bottom of the stage's bar (`h` tall, at `x`), and its caption.
 */
function remainderNodes(d: CascadeDraw, c: number, x: number, h: number, rem: number, prev: number, dropLabel: string) {
  const { cfg, style, plot, barW, fmt } = d;
  // The column is ONE bar split in two: the colored segment above is
  // what continues, this gray segment is what stops here. They are
  // flush, share the bar width, and their heights are exact — so the
  // block's span is identical to the previous column's continuing
  // segment, and a column can never outgrow what feeds it.
  const segY = plot.y + h;
  const segH = d.toH(rem);
  const remPct = prev > 0 ? rem / prev : null;
  const caption = dropLabel || cfg.labels?.other || "Other";
  const numbers = `${formatNumber(rem, fmt)}${
    remPct != null ? ` (${formatPercent(remPct, shareDecimals(remPct, 1), false, cfg.numberFormat?.locale)})` : ""
  }`;
  const block: SceneNode = {
    kind: "rect",
    x,
    y: segY,
    w: barW,
    h: segH,
    fill: style.neutral,
    stroke: style.background,
    strokeWidth: 0.75,
    name: `drop-${c}`,
  };
  if (!d.segmentLabels) return [block];
  return [
    block,
    ...remainderLabels(d, c, x, { y: segY, h: segH }, { caption, value: formatNumber(rem, fmt), numbers }),
  ];
}

/**
 * Cascade / decomposition chart: each stage's bar is a subset of the
 * previous one, read left to right (Total → Answered → With a case →
 * Solved…). Bars are top-aligned on one volume scale; the complement of
 * each split ("Dropped", "Without a case") hangs as a muted box at the
 * split point, labeled with value and % of the previous stage.
 *
 * Category syntax: "Stage | Drop label | Group header" — part 2 captions
 * the remainder box of the split INTO this stage; consecutive stages
 * sharing part 3 get one spanning header band.
 */
export function layoutCascade(cfg: ChartConfig, style: ChartStyle, decor: Decorations): LayoutResult {
  const { data } = cfg;
  const fs = style.fontSize;
  const parts = data.categories.map((c) => c.split("|").map((p) => p.trim()));
  const stages = parts.map((p) => p[0] ?? "");
  const dropLabels = parts.map((p) => p[1] ?? "");
  const groups = parts.map((p) => p[2] ?? "");
  const n = stages.length;
  const { plot: values, raw } = firstSeriesValues(data, n);
  // Valid cascades decrease, so the first stage IS the max; scaling by the
  // max keeps malformed (growing) data inside the plot instead of overflowing.
  //
  // `|| 1` guards only the all-zero case. A floor of 1 here — `Math.max(...values,
  // 1)` — also clamped any cascade whose data is below 1, and a cascade has no
  // value axis to show why: [0.09, 0.06, 0.03] drew its first stage, which is the
  // chart's whole reference, at 25.6pt of a 284pt plot.
  const v0 = Math.max(0, maxOf(values)) || 1;

  const titleH = titleHeight(cfg, style);
  const hasGroups = groups.some(Boolean);
  const groupH = hasGroups ? fs * 1.7 : 0;
  const plot = fitPlot(cfg, {
    x: 2,
    y: titleH + groupH + (hasGroups ? 4 : 0),
    w: cfg.width - 4,
    // The last term is the OUTSIDE drop label. A block too thin for text inside
    // it gets its caption underneath (see `captionBelow`), and the plot did not
    // reserve for that — so on an ordinary 480x300 cascade the caption was drawn
    // 7.5pt into the footnote's band, dark text over dark text.
    //
    // Reserved rather than clamped: clamping the label up to clear the footnote
    // puts it on its own block, and where two thin blocks end together it stacks
    // BOTH captions at the same y, which is a worse collision than the one it
    // fixes. A decomposition ends in thin blocks by its nature, so this is a row
    // the chart nearly always needs.
    h: cfg.height - titleH - groupH - (hasGroups ? 4 : 0) - footnoteH(cfg, style, decor) - 4 - fs * 1.2,
  });
  // The group band is chrome, and `fitPlot` is allowed to overrun it.
  //
  // The plot reserves `groupH` above itself, but `fitPlot` grows the plot UP
  // from the bottom edge it was given — deliberately, because that edge is the
  // baseline and moving it changes what the chart claims. On a frame too short
  // to pay for its chrome the floored plot therefore rises back through the
  // very band it reserved: at 300x60 the band occupies y 22-37 and the blocks'
  // captions land at 29.5-32, inside it.
  //
  // So the headers are DROPPED when the reservation did not survive, which is
  // the answer the radar, sunburst, tilemap and pie reservations already give.
  // A header drawn across the bars it names is not a header, and keeping the
  // bars is the right way round: they are the chart.
  const groupsFit = !hasGroups || plot.y >= titleH + groupH;
  const slotW = plot.w / Math.max(1, n);
  const barW = slotW * 0.91;
  const fmt = resolveFormat(values, cfg.numberFormat);
  // The share of each stage that prints one, "(100.0%)" being wider than most.
  const shares = values.flatMap((v, c) => {
    const pct = shareOf(raw, values, c);
    return pct === null ? [] : [shareText(cfg, pct)];
  });
  const numberFs = Math.min(
    sizeForAll(
      values.map((v) => formatNumber(v, fmt)),
      barW - 4,
      fs,
      Math.min(fs, MIN_LABEL_FS),
      true,
    ),
    sizeForAll(shares, barW - 4, fs, Math.min(fs, MIN_LABEL_FS), false),
  );
  const draw: CascadeDraw = {
    cfg,
    style,
    fs,
    plot,
    slotW,
    barW,
    toH: (v) => (v / v0) * plot.h,
    fmt,
    numberFs,
    nameFs: stageNameSize(stages, barW - 4, fs),
    segmentLabels: decor.segmentLabels,
    categoryAxis: decor.categoryAxis,
  };

  const nodes: SceneNode[] = [];
  const titleN = titleNode(cfg, style);
  if (titleN) nodes.push(titleN);
  if (groupsFit && hasGroups) pushAll(nodes, groupHeaderNodes(draw, groups, titleH));

  const columnTop: number[] = [];
  const centers: number[] = [];
  // On a chart too low for its title the bars stand in the title's band, and no label goes there.
  const underTitle = titleInkBottom(cfg, style);
  const clear = (t: SceneNode) => t.kind !== "text" || t.y + ((t.h ?? 0) - t.fontSize) / 2 >= underTitle;
  values.forEach((v, c) => {
    const x = plot.x + slotW * c + (slotW - barW) / 2;
    centers.push(x + barW / 2);
    columnTop.push(plot.y);
    const h = Math.max(2, draw.toH(v));
    /**
     * KNOWN — and something a share can honestly be taken OF.
     *
     * Unknown in, unknown out: a blank cell used to make this a 100% drop, and
     * the null half of this gate fixed that. A NEGATIVE stage does the same
     * thing by the same route, because `values` is the CLAMPED array and -50
     * arrives here as 0: the stage got no bar and no label, and the remainder
     * box beside it read "Other: 1,000 (100.0%)" — a total wipe-out that never
     * happened, computed from a clamp, on a sheet whose only fault was a sign.
     *
     * A cascade stage is a surviving count. Negative is not a 100% drop; it is
     * a number no share can be taken of.
     */
    const known = isKnown(raw, c);
    const pct = shareOf(raw, values, c);
    pushAll(nodes, stageNodes(draw, c, stages[c], v, x, h, pct).filter(clear));

    // Remainder box: what the previous stage lost at this split.
    // `known`, or the remainder is invented: with a blank stage clamped to 0 the
    // subtraction said the whole of the previous stage was lost and captioned it
    // "Other: 1,000 (100.0%)". If we do not know this stage, we do not know what
    // stopped here.
    const rem = c > 0 && known ? Math.max(0, values[c - 1] - v) : 0;
    if (rem > 0) pushAll(nodes, remainderNodes(draw, c, x, draw.toH(v), rem, values[c - 1], dropLabels[c]));
  });

  return {
    nodes,
    anchors: {
      categoryX: centers,
      categoryWidth: values.map(() => barW),
      columnTop,
      columnValue: values,
      baselineY: plot.y + plot.h,
      plot,
    },
  };
}
