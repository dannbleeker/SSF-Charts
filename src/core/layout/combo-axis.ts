/**
 * The secondary value axis of a combo: the strip of tick numbers beside (or above) the
 * plot, the room it asks of the base chart, and the scale the lines are drawn on.
 */
import { differenceStandsPast } from "./frame";
import type { ChartConfig, ChartStyle, LayoutAnchors, NumberFormat, Decorations } from "../types";
import { textWidth, type LineNode, type SceneNode, type TextNode } from "../scene";
import { formatNumber, niceTicks, percentSuffix, resolveAxisFormat, tickStepFloor } from "../format";
import { CLIP_SLACK, MIN_LABEL_FS, printsOnTitle, tickGapScale, type Frame } from "./frame";
import { tightBox } from "../collide";
import { maxOf, minOf } from "../agg";

/**
 * The number format of a combo's line values. A Pareto's cumulative line is a PERCENTAGE of the bars, not a quantity
 * in the bars' unit: it takes the chart's decimals and locale, the percent sign in place of the data's suffix, and no
 * forced sign.
 */
export function lineNumberFormat(cfg: ChartConfig): ChartConfig["numberFormat"] {
  if (!cfg.pareto) return cfg.numberFormat;
  return { decimals: "auto", ...cfg.numberFormat, suffix: percentSuffix(cfg.numberFormat?.locale), forceSign: false };
}

/**
 * The one shift that brings a sideways secondary strip onto the canvas, `ats` being where its labels are centred and
 * `half` half of each box (`boxW` wide). The boxes are `fs * 3.4` wide, wider than most numbers in them, so a box that
 * hangs off an end does not mean the ink does. The shift the boxes ask for stands wherever it keeps every label's INK
 * whole (the frame clip cuts a number whose ink is off the canvas, "-10…" for -100); otherwise it is the smallest that
 * does, and NaN when the ink of the whole strip is wider than the canvas: dropped rather than crushed.
 */
function sidewaysStripShift(ats: number[], inks: number[], boxW: number, half: number, canvasW: number): number {
  // The boxes' rule: each is `boxW` wide, centred on its tick.
  const lefts = ats.map((q) => q - half);
  const under = minOf(lefts);
  const over = maxOf(lefts) + boxW - canvasW;
  if (under < 0 && over > 0) return NaN;
  const shift = under < 0 ? -under : over > 0 ? -over : 0;
  // And the ink's, which is what the clip reads.
  const on = (s: number) =>
    ats.every((q, i) => q + s - inks[i] / 2 >= -CLIP_SLACK && q + s + inks[i] / 2 <= canvasW + CLIP_SLACK);
  if (on(shift)) return shift;
  const lo = minOf(ats.map((q, i) => q - inks[i] / 2));
  const hi = maxOf(ats.map((q, i) => q + inks[i] / 2));
  if (hi - lo > canvasW) return NaN;
  return lo < 0 ? -lo : hi > canvasW ? canvasW - hi : 0;
}

/**
 * Where the upright strip starts: just right of the plot, pulled in from the canvas's edge, and never left of a
 * difference arrow (`arrowEnd`, 0 without one) while the box still fits beside it.
 */
const stripX = (plotRight: number, arrowEnd: number, boxW: number, canvasW: number): number =>
  Math.max(0, Math.min(Math.max(arrowEnd, Math.min(plotRight + 2, canvasW - boxW)), canvasW - boxW));

/**
 * The width the plot gives up so the upright SECONDARY value axis has a gutter of its own, or 0 while its labels are
 * neither cut nor against the last bar (most charts of up to five columns). Without a gutter the strip's box is
 * `fs * 3.4` pinned at the canvas's edge, so a long label is cut by the frame clip ("20,00…" for 20,000,000) or
 * stands on the last bar. Reserving a gutter for every dual-axis chart would shrink the roomy ones, so it is reserved
 * only where labels would be cut or stand on the last bar (`barsRight`), and only by what they need, capped at a
 * share of the chart beyond which `secondaryStrip` shrinks what is left.
 *
 * Asked of the plot the base chart laid out, so the caller lays it out again at the narrower width: the margins beside
 * the plot (series names, a difference arrow's room) are the base's, and nothing here knows them.
 */
export function secondaryStripRoom(
  lineMin: number,
  lineMax: number,
  fmt: Partial<NumberFormat> | undefined,
  fs: number,
  plot: Frame,
  canvasW: number,
  barsRight: number,
  /** Where a difference arrow past the last category ends (`differenceArrowEnd`), 0 without one. */
  arrowEnd: number,
): number {
  const ticks = niceTicks(Math.min(0, lineMin), lineMax, 5, tickStepFloor(fmt));
  const axisFmt = resolveAxisFormat(ticks, fmt);
  const min = ticks[0];
  const max = ticks[ticks.length - 1];
  const toY = (v: number) => plot.y + plot.h - ((v - min) / (max - min || 1)) * plot.h;
  // The size the labels will be drawn at, the one `layoutCombo` fits them to.
  const scale = tickGapScale(fs * 0.9, ticks, toY, plot.h, () => fs * 1.4);
  const ink = Math.max(0, maxOf(ticks.map((t) => textWidth(formatNumber(t, axisFmt), fs * 0.9 * scale))));
  const right = plot.x + plot.w;
  // Where the strip starts today, and whether its widest label is cut there.
  if (scale <= 0) return 0;
  const boxW = fs * 3.4 * scale;
  // Or the widest label does not fit between the arrow and the chart's edge.
  if (arrowEnd && arrowEnd + Math.max(boxW, ink + 2) > canvasW)
    return Math.max(0, Math.min(arrowEnd + Math.max(ink + 4, boxW + 2) - canvasW, canvasW * 0.4));
  const left = stripX(right, arrowEnd, boxW, canvasW);
  // Or the strip starts on the last bar, whose fill its grey numbers are lost on, or against it.
  if (left < barsRight + 2) return Math.min(right + Math.max(ink + 4, boxW + 2) - canvasW, canvasW * 0.4);
  if (left + ink <= canvasW + CLIP_SLACK) return 0;
  return Math.min(right + ink + 4 - canvasW, canvasW * 0.4);
}

/**
 * Where a difference arrow standing past the last category ends, 0 without one: ten points past the mark to its line,
 * four more to its head. A mekko's columns draw none.
 */
export function differenceArrowEnd(cfg: ChartConfig, decor: Decorations, a: LayoutAnchors): number {
  if (cfg.combo?.columns === "mekko" || !differenceStandsPast(cfg, decor)) return 0;
  const last = a.categoryX.length - 1;
  return a.categoryX[last] + a.categoryWidth[last] / 2 + 14;
}

/** The height of the sideways strip's row, in font sizes. */
export const SECONDARY_ROW = 1.5;

/**
 * The box and the size of the SECONDARY value axis's tick labels, given the size its ticks' spacing allows
 * (`gapScale`, as `tickGapScale` answers it). Where `secondaryStripRoom` could not give a gutter (it is capped) this
 * is what is left.
 *
 * Upright, the box widens to the label and the strip slides left over the plot by the difference; a label the
 * existing box holds keeps it. A label that would need more than a share of the chart shrinks to that share, and a
 * strip below the floor returns `scale: 0`: dropped, never a number cut in half.
 *
 * Sideways the labels are CENTRED on their ticks and the boxes stay as they were: a centred label is cut only by the
 * canvas, so the caller moves the strip as a block and checks it with `inks` (`sidewaysStripShift`).
 */
function secondaryStrip(
  texts: string[],
  fs: number,
  gapScale: number,
  sideways: boolean,
  plotRight: number,
  canvasW: number,
  arrowEnd: number,
): { boxW: number; scale: number; inks: number[] } {
  const boxW = fs * 3.4 * gapScale;
  const inksAt = (scale: number) => texts.map((t) => textWidth(t, fs * 0.9 * scale));
  const inks = inksAt(gapScale);
  if (gapScale <= 0 || sideways) return { boxW, scale: gapScale, inks };
  const ink = Math.max(0, maxOf(inks));
  const left = (w: number) => stripX(plotRight, arrowEnd, w, canvasW);
  if (left(boxW) + ink <= canvasW + CLIP_SLACK) return { boxW, scale: gapScale, inks };
  const cap = canvasW * 0.4;
  if (ink + 2 <= cap) return { boxW: Math.max(boxW, Math.ceil(ink) + 2), scale: gapScale, inks };
  const scale = (gapScale * (cap - 2)) / ink;
  return fs * 0.9 * scale >= MIN_LABEL_FS ? { boxW: cap, scale, inks: inksAt(scale) } : { boxW, scale: 0, inks };
}

/**
 * The secondary value axis of a combo: its own scale over the line series, and the strip of tick numbers that labels
 * it. Returns the value→coordinate map the lines are drawn with and the strip's text nodes; `obstacles` is what the
 * base chart has drawn already, which the strip yields to. Upright no gutter is reserved for it (`secondaryStripRoom` makes
 * one only where numbers would be cut), and a small sideways chart has no row for it, so a tick's number is left out rather than land on
 * something drawn first.
 */
export function secondaryAxis(
  cfg: ChartConfig,
  style: ChartStyle,
  anchors: LayoutAnchors,
  obstacles: readonly SceneNode[],
  lineMin: number,
  lineMax: number,
  arrowEnd: number,
): { toY: (v: number) => number; nodes: SceneNode[] } {
  const H = !!cfg.horizontal;
  const fs = style.fontSize;
  // Span down to any negative line value, not just up from 0, or a negative point would map below the plot floor. The
  // top is the line's own maximum (`niceTicks(0, 0)` = [0, 1] guards an all-zero line), so a line of fractions is not
  // put on a 0.0 / 0.5 / 1.0 strip.
  const ticks2 = niceTicks(Math.min(0, lineMin), lineMax, 5, tickStepFloor(lineNumberFormat(cfg)));
  const min2 = ticks2[0];
  const max2 = ticks2[ticks2.length - 1];
  const plot = anchors.plot;
  const lineToY = H
    ? (v: number) => plot.x + ((v - min2) / (max2 - min2 || 1)) * plot.w
    : (v: number) => plot.y + plot.h - ((v - min2) / (max2 - min2 || 1)) * plot.h;
  const fmt2 = resolveAxisFormat(ticks2, lineNumberFormat(cfg));
  /**
   * How much of its size this strip may keep, from the gap between its own ticks; zero drops the numbers. The two orientations need different dimensions (`tickGapScale`'s `want`): sideways the
   * labels sit at one y and spread along x, so a label needs its WIDTH; upright they stack down the right edge, so it
   * needs a line height.
   */
  const gapScale2 = tickGapScale(
    fs * 0.9,
    ticks2,
    lineToY,
    H ? plot.w : plot.h,
    H ? (t) => textWidth(formatNumber(t, fmt2), fs * 0.9) + 2 : () => fs * 1.4,
  );
  /**
   * The box and size the labels are drawn at once their WIDTH has had its say (`secondaryStrip`): the gap above fits
   * them to each other, not to the box.
   */
  const texts2 = ticks2.map((t) => formatNumber(t, fmt2));
  const {
    boxW,
    scale: tickScale2,
    inks,
  } = secondaryStrip(texts2, fs, gapScale2, H, plot.x + plot.w, cfg.width, arrowEnd);
  /**
   * THE STRIP YIELDS TO WHATEVER IS ALREADY THERE. A small chart has no gutter or row for it, so sideways it can be pinned onto the
   * title and upright it can land on the category names, the primary axis, the legend or the series names. The strip
   * is the add-on, placed after the base chart, so it gives way: a tick that cannot be labelled goes without its
   * number. Tested against `obstacles` as it stands now (the base chart plus the title); what is drawn
   * after is the overlay's own.
   */
  const placedText = obstacles.filter((n): n is TextNode => n.kind === "text" && !!String(n.text).trim()).map(tightBox);
  const landsOnSomething = (x: number, y: number, w: number, h: number) =>
    placedText.some((b) => x < b.x + b.w && b.x < x + w && y < b.y + b.h && b.y < y + h);
  /**
   * One shift for the WHOLE sideways strip, not a clamp per label: the labels are spaced along x, so clamping the last
   * one closes the gap the fit above just opened. Moving all of them by the same amount keeps every gap as measured,
   * and where the strip is wider than the chart the numbers are dropped rather than crushed. Upright every label
   * shares one x, so clamping already moves the strip as a block.
   */
  const stripShift =
    H && tickScale2 > 0 ? sidewaysStripShift(ticks2.map(lineToY), inks, boxW, fs * 1.7 * tickScale2, cfg.width) : 0;
  // Placed by what the numbers need, not by their whole box, so a short one does not stand over the zero line's end.
  const need = Math.min(boxW, Math.ceil(Math.max(0, maxOf(inks))) + 4);
  const nodes: SceneNode[] = [];
  for (const t of tickScale2 > 0 && !Number.isNaN(stripShift) ? ticks2 : []) {
    // The base chart's own axis sits below (horizontal) or left (vertical), so the secondary strip goes on the
    // opposite side: above the plot for bars, right of it for columns, pinned to the canvas top when the chrome left
    // no room.
    const q = lineToY(t);
    // NOT ON THE TITLE, and not off the top of the chart: upright, the topmost label is centred on its tick, half a
    // box above the plot's ceiling. A tick that cannot be labelled inside the chart goes without its number.
    if (!H && printsOnTitle(cfg, style, q - fs * 0.7)) continue;
    // And not on anything the base chart already drew — see `landsOnSomething`.
    const tx = H ? q - fs * 1.7 * tickScale2 + stripShift : stripX(plot.x + plot.w, arrowEnd, need, cfg.width);
    const tw = H ? boxW : Math.min(boxW, cfg.width - tx);
    const ty = H ? Math.max(0, plot.y - fs * SECONDARY_ROW * tickScale2) : q - fs * 0.7 * tickScale2;
    if (landsOnSomething(tx, ty, tw, fs * 1.4 * tickScale2)) continue;
    nodes.push({
      kind: "text",
      // No gutter is reserved, so on a column chart whose plot runs to the canvas edge the label is clamped onto the
      // canvas, overlapping the plot's last points: cheaper than a label off the chart, which the frame clip removes.
      // Sideways the correction is `stripShift`, applied to every label alike.
      x: tx,
      y: ty,
      w: tw,
      h: fs * 1.4 * tickScale2,
      text: formatNumber(t, fmt2),
      fontSize: fs * 0.9 * tickScale2,
      color: style.mutedText,
      align: H ? "center" : "left",
      valign: "middle",
      name: "secondary-axis",
    });
  }
  return { toY: lineToY, nodes };
}

/**
 * The zero line stops short of a second-axis number it would run through, where the strip stands over the plot's end,
 * but never back past a bar that stands on it.
 */
export function endBaselineAtStrip(nodes: readonly SceneNode[], strip: readonly SceneNode[]): void {
  const base = nodes.find((n): n is LineNode => n.kind === "line" && n.name === "baseline");
  if (!base) return;
  const y = base.y1;
  const through = strip.filter((t): t is TextNode => t.kind === "text" && t.y < y && y < t.y + t.h && t.x < base.x2);
  if (!through.length) return;
  const bars = nodes.flatMap((n) => (n.kind === "rect" && n.y <= y + 0.5 && y <= n.y + n.h + 0.5 ? [n.x + n.w] : []));
  base.x2 = Math.max(minOf(through.map((t) => t.x)) - 2, Math.min(maxOf(bars, 0), base.x2));
}
