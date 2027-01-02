import type { ChartConfig, ChartStyle, Decorations, NumberFormat } from "../types";
import {
  contrastInk,
  ellipsizeName,
  extraLinesHeight,
  labelLines,
  lineCount,
  nameBeside,
  textWidth,
  type SceneNode,
} from "../scene";
import { restName } from "../authored-text";
import { clipToWidth } from "../elements";
import { formatNumber, formatPercent, resolveFormat, shareDecimals } from "../format";
import { MIN_LABEL_FS, titleInkBottom, firstSeriesValues, fitPlot, footnoteH, titleHeight, titleNode } from "./frame";
import type { LayoutResult } from "./column";
import { seriesColor } from "../style";
import { maxOf, pushAll } from "../agg";

/** A label on one line, where what holds it has no room for its breaks. */
const onOneLine = (text: string): string => labelLines(text).join(" ");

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
  /** The height of the row over the bars that names a stage whose bar holds no line of text; 0 where every bar does. */
  overH: number;
}

/** Spanning group header bands over consecutive same-group stages. */
function groupHeaderNodes(d: CascadeDraw, groups: string[], titleH: number, bandH: number): SceneNode[] {
  const { style, fs, plot, slotW, barW } = d;
  const n = groups.length;
  const nodes: SceneNode[] = [];
  let start = 0;
  for (let c = 1; c <= n; c++) {
    if (c === n || groups[c] !== groups[start]) {
      if (groups[start]) {
        const x1 = plot.x + slotW * start + (slotW - barW) / 2;
        const x2 = plot.x + slotW * (c - 1) + (slotW + barW) / 2;
        const size = captionSize(groups[start], x2 - x1, fs, true);
        nodes.push(
          { kind: "rect", x: x1, y: titleH, w: x2 - x1, h: bandH, fill: style.neutral, name: `group-${start}` },
          {
            kind: "text",
            x: x1,
            y: titleH,
            w: x2 - x1,
            h: bandH,
            // Centred in its band, so clipped to the band it names.
            text: clipToWidth(groups[start], size, x2 - x1, true),
            fontSize: size,
            bold: true,
            color: contrastInk(style.neutral, style.background),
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
  const one =
    h >= fs * 1.3 ? [...(d.categoryAxis ? [nameBeside(name, number), nameBeside(name, value)] : [number]), value] : [];
  const fits = (text: string) => textWidth(text, fs) <= room;
  const under = two.find(fits);
  const alone = under ?? one.find(fits);
  return under ? [name, under] : alone ? [alone] : undefined;
}

/** The least height of a bar that holds one line, of its name or its number. */
const oneLineH = (nameFs: number, numberFs: number): number => Math.min(numberFs, nameFs) * 1.3;

/** The name and number of a stage whose bar holds neither, over the bar. A stage that is blank, or no count, has no number. */
function stageNameOver(d: CascadeDraw, c: number, x: number, name: string, value: string): SceneNode[] {
  const size = Math.min(d.numberFs, d.nameFs);
  const [text, numbers] = [d.categoryAxis ? name : "", d.segmentLabels ? value : ""];
  const shown =
    text && numbers
      ? ellipsizeName(text, numbers, size, false, d.barW, "value")
      : clipToWidth(text || numbers, size, d.barW);
  if (!shown) return [];
  return [
    {
      kind: "text",
      x,
      y: d.plot.y - d.overH,
      w: d.barW,
      h: d.overH,
      text: shown,
      fontSize: size,
      color: d.style.text,
      align: "center",
      valign: "middle",
      name: `stage-label-${c}-0`,
    },
  ];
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
function stageNameSize(stages: string[], room: number, fs: number, bold = false): number {
  const size = sizeForAll(stages, room, fs, fs * 0.75, bold);
  return stages.every((x) => textWidth(x, size, bold) <= room) ? size : fs;
}

/** The same rule for one caption of its own: a group's name, or a remainder's. */
const captionSize = (text: string, room: number, fs: number, bold = false) => stageNameSize([text], room, fs, bold);

/**
 * Stage `c`'s bar at `x`, `h` tall, with its in-bar text: the stage name near the top,
 * the value and the share of the previous stage (`pct`) centred.
 */
function stageNodes(
  d: CascadeDraw,
  c: number,
  stage: string,
  v: number,
  x: number,
  h: number,
  pct: number | null,
  counted: boolean,
) {
  const { style, fs, plot, barW, fmt, numberFs, nameFs } = d;
  const fill = seriesColor(style, c, d.cfg.data.series[0]?.colors?.[c]);
  const ink = contrastInk(fill, style.background);
  const nodes: SceneNode[] = [{ kind: "rect", x, y: plot.y, w: barW, h, fill, name: `stage-${c}` }];
  if (d.overH && h < oneLineH(nameFs, numberFs))
    return [...nodes, ...stageNameOver(d, c, x, onOneLine(stage), counted ? formatNumber(v, fmt) : "")];
  // A name of several lines keeps them where the bar has room for them all, and stands on one line where it has not.
  // Which rows the bar has at all is asked of the one line, so a break in a name takes no number off its bar.
  const extra = extraLinesHeight(lineCount(stage), nameFs);
  const lineTotal = 1 + (pct != null ? 1 : 0) + 1;
  const holds = (more: number) => h >= fs * (2.2 + (lineTotal - 1) * 1.4) + more && h * 0.32 >= fs * 1.86 + more;
  const lines = [
    { text: holds(extra) ? stage : onOneLine(stage), y: plot.y + h * 0.18, bold: false, size: nameFs },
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
  // The bar-height guard below is a pre-filter, not the real test: the lines sit at FRACTIONS of the bar's height, so
  // the gap between them shrinks with the bar while their ink does not. The real check is the gap each line leaves
  // the last one, measured.
  let lastCentre = -Infinity;
  const [name, value, share] = lines.map((l) => l.text);
  // A bar too low for the name near its top holds it in the middle, with or without the numbers.
  const onlyName = name && d.categoryAxis && h >= oneLineH(nameFs, numberFs) && h < fs * 2.2 ? [name] : undefined;
  const numbered = d.segmentLabels && !holds(0) ? shortStageRows(d, name, value, share, barW - 4, h) : undefined;
  const rows = numbered ?? onlyName;
  if (rows) {
    const size = Math.min(numberFs, nameFs);
    // Of the size the rows are printed in, which is the one `shortStageRows` asks the bar's height for.
    const rowH = size * 1.3;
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
    // Each is centred in its box, so their centres carry the spacing.
    const more = i === 0 ? extraLinesHeight(lineCount(line.text), line.size) : 0;
    const centre = line.y + fs * 0.7 + more;
    if (centre - lastCentre < line.size * 1.05) break;
    lastCentre = centre;
    nodes.push({
      kind: "text",
      x: x + 2,
      y: line.y,
      w: barW - 4,
      h: fs * 1.4 + more,
      // Clipped to the bar it labels (centred, so a wider name would spill out of both sides).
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
 * A caption under the block ending at `blockBottom`, centred on the bar at `x`. Clipped to what the chart can hold,
 * then the centre nudged by exactly the overflow (a caption wider than the block would otherwise spill off the left of
 * the chart for the first column and off the right for the last); a caption that fits is centred on its block.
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
  // One row is kept under the block for it.
  text = onOneLine(text);
  const boxW = barW + slotW * 0.09;
  const room = Math.min(boxW, cfg.width);
  // Up to a quarter smaller where that shows it whole, as a stage's name.
  const lf = captionSize(numbers ? nameBeside(`${text}:`, numbers) : text, room, fs * 0.85);
  // With `numbers`, the caption is what is cut: the value after it stays.
  const shown = numbers ? ellipsizeName(`${text}:`, numbers, lf, false, room, "value") : clipToWidth(text, lf, room);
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
  const caption = onOneLine(words.caption);
  // The block's own two rows hold the caption's breaks only where it has the height for them.
  const extra = extraLinesHeight(lineCount(words.caption), fs * 0.9);
  const captionTall = seg.h >= fs * 2.9 + extra * 2 ? words.caption : caption;
  const more = extraLinesHeight(lineCount(captionTall), fs * 0.9);
  // Set smaller before anything goes, and then the share goes: a number cut in half is no number.
  const sizeOf = (text: string) => sizeForAll([text], barW - 4, fs * 0.9, MIN_LABEL_FS, false);
  const fits = (text: string) => textWidth(text, sizeOf(text)) <= barW - 4;
  const numbers = fits(words.numbers) ? words.numbers : words.value;
  const numbersFs = sizeOf(numbers);
  const holds = fits(numbers);
  const oneLine = nameBeside(`${caption}:`, numbers);
  const ink = contrastInk(style.neutral, style.background);
  const segY = seg.y;
  const segH = seg.h;
  // Labels adapt to the segment, never the other way around, and none is drawn inside the TITLE's band: `fitPlot` grows
  // the plot up from its bottom edge when the frame cannot pay for its chrome, so the bars can end up over the title,
  // but a caption there would be read as the title's. The blocks stay (they are the data).
  const fitsOneLine = textWidth(oneLine, fs * 0.9) <= barW - 6;
  const clearOfTitle = segY >= titleInkBottom(cfg, style);
  if (!clearOfTitle) return []; // nothing: the block is inside the title's band
  if (segH >= fs * 2.9 && !fitsOneLine && holds) {
    // Tall enough for two lines: caption over numbers, inside.
    const captionFs = captionSize(captionTall, barW - 4, fs * 0.9);
    return [
      {
        kind: "text",
        x: x + 2,
        y: segY + segH / 2 - fs * 1.35 - more,
        w: barW - 4,
        h: fs * 1.4 + more,
        text: clipToWidth(captionTall, captionFs, barW - 4),
        fontSize: captionFs,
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
  // The column is ONE bar split in two: the coloured segment above continues, this grey one stops here. They are
  // flush, share the bar width, and their heights are exact, so a column can never outgrow what feeds it.
  const segY = plot.y + h;
  // The foot is where the two shares put it: a stage too small to see is drawn 2pt tall, and that is taken from this one.
  const segH = Math.max(0, d.toH(prev - rem) + d.toH(rem) - h);
  const remPct = prev > 0 ? rem / prev : null;
  const caption = dropLabel || restName(cfg.labels);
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
  // Valid cascades decrease, so the first stage IS the max; scaling by the max keeps malformed (growing) data inside
  // the plot. `|| 1` guards only the all-zero case: a floor of 1 would clamp every cascade whose data is below 1, and
  // a cascade has no value axis to show why.
  const v0 = Math.max(0, maxOf(values)) || 1;

  const titleH = titleHeight(cfg, style);
  const hasGroups = groups.some(Boolean);
  const headerH = fs * 1.5 + extraLinesHeight(maxOf(groups.map((g) => labelLines(g).length)), fs);
  const groupH = hasGroups ? headerH + fs * 0.2 : 0;
  const plot = fitPlot(cfg, {
    x: 2,
    y: titleH + groupH + (hasGroups ? 4 : 0),
    w: cfg.width - 4,
    // The last term is the OUTSIDE drop label: a block too thin for text gets its caption underneath (`captionBelow`),
    // so the plot reserves a row for it. Reserved rather than clamped, since clamping a caption up to clear the
    // footnote puts it on its own block, and thin blocks ending together would stack both captions at one y.
    h: cfg.height - titleH - groupH - (hasGroups ? 4 : 0) - footnoteH(cfg, style, decor) - 4 - fs * 1.2,
  });
  // The group band is chrome, and `fitPlot` is allowed to overrun it: it grows the plot UP from the bottom edge (the
  // baseline, which must not move), so on a frame too short for its chrome the plot rises back through the band
  // reserved above it. The headers are then DROPPED: a header drawn across the bars it names is not a header, and the
  // bars are the chart.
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
  // Sized as one line each, as a name with a space is: a name that has to stand so is then never cut for its break.
  const nameFs = stageNameSize(stages.map(onOneLine), barW - 4, fs);
  // A bar too low for any text has its name and number over it, in a row taken from the plot.
  const tooLow = values.some((v) => (v / v0) * plot.h < oneLineH(nameFs, numberFs));
  const overH = tooLow && (decor.segmentLabels || decor.categoryAxis) && plot.h > fs * 6 ? fs * 1.4 : 0;
  plot.y += overH;
  plot.h -= overH;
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
    nameFs,
    segmentLabels: decor.segmentLabels,
    categoryAxis: decor.categoryAxis,
    overH,
  };

  const nodes: SceneNode[] = [];
  const titleN = titleNode(cfg, style);
  if (titleN) nodes.push(titleN);
  if (groupsFit && hasGroups) pushAll(nodes, groupHeaderNodes(draw, groups, titleH, headerH));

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
    // KNOWN, and something a share can honestly be taken OF. `values` is the CLAMPED array, so a blank or a negative
    // stage arrives as 0 and would read as a 100% drop ("Other: 1,000 (100.0%)") on a sheet whose only fault was a
    // sign. A cascade stage is a surviving count: negative is not a drop but a number no share can be taken of.
    const known = isKnown(raw, c);
    const pct = shareOf(raw, values, c);
    pushAll(nodes, stageNodes(draw, c, stages[c], v, x, h, pct, raw[c] !== null && raw[c]! >= 0).filter(clear));

    // Remainder box: what the previous stage lost at this split, only where `known`: a stage we do not know says
    // nothing about what stopped there.
    const rem = c > 0 && known ? Math.max(0, values[c - 1] - v) : 0;
    if (rem > 0) pushAll(nodes, remainderNodes(draw, c, x, h, rem, values[c - 1], dropLabels[c]));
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
