/**
 * The secondary value axis of a combo: the strip of tick numbers beside (or above) the
 * plot, the room it asks of the base chart, and the scale the lines are drawn on.
 */
import type { ChartConfig, ChartStyle, LayoutAnchors, NumberFormat } from "../types";
import { textWidth, type SceneNode, type TextNode } from "../scene";
import { formatNumber, niceTicks, percentSuffix, resolveAxisFormat, tickStepFloor } from "../format";
import { CLIP_SLACK, MIN_LABEL_FS, printsOnTitle, tickGapScale, type Frame } from "./frame";
import { tightBox } from "../collide";
import { maxOf, minOf } from "../agg";

/**
 * The number format of a combo's line values. A Pareto's cumulative line is a
 * PERCENTAGE of the bars, not a quantity in the bars' unit: "50 k€" over a cost
 * chart read as money. It takes the chart's decimals and locale, the percent sign
 * in place of the data's suffix, and no forced sign.
 */
export function lineNumberFormat(cfg: ChartConfig): ChartConfig["numberFormat"] {
  if (!cfg.pareto) return cfg.numberFormat;
  return { decimals: "auto", ...cfg.numberFormat, suffix: percentSuffix(cfg.numberFormat?.locale), forceSign: false };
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
  const under = minOf(lefts);
  const over = maxOf(lefts) + boxW - canvasW;
  if (under < 0 && over > 0) return NaN; // wider than the canvas — see below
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
 * The width the plot gives up so the upright SECONDARY value axis has a gutter of its
 * own, or 0 while its labels are neither cut nor against the last bar, which is most charts of up to five columns.
 *
 * Without it the strip reserves no gutter: the plot runs to the canvas edge and the strip
 * overlaps its last few points rather than draw off the chart, and its box is
 * `fs * 3.4` pinned at the canvas's edge, whatever the numbers in it are. A label of
 * eight figures is 49pt, so the frame clip made "20,00…" of 20,000,000. Reserving a
 * gutter for every dual-axis chart was refused (it shrinks the roomy ones that have
 * no collision to fix), so it is reserved only where the labels would be cut or stand on
 * the last bar (`barsRight`), and only by what they need: the plot's right edge moves in until the strip, widened to
 * its widest label, stands in the room that frees — clear of the bars, not over them
 * in grey on blue. Capped at a share of the chart, beyond which `secondaryStrip`
 * shrinks what is left.
 *
 * Asked of the plot the base chart laid out, so the caller lays it out again at the
 * narrower width: the margins beside the plot (series names, a difference arrow's
 * room) are the base's, and nothing here knows them.
 */
export function secondaryStripRoom(
  lineMin: number,
  lineMax: number,
  fmt: Partial<NumberFormat> | undefined,
  fs: number,
  plot: Frame,
  canvasW: number,
  barsRight: number,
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
  const left = Math.max(0, Math.min(right + 2, canvasW - boxW));
  // Or the strip starts on the last bar, whose fill its grey numbers are lost on, or against it.
  if (left < barsRight + 2) return Math.min(right + Math.max(ink + 4, boxW + 2) - canvasW, canvasW * 0.4);
  if (left + ink <= canvasW + CLIP_SLACK) return 0;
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
  const ink = Math.max(0, maxOf(inks));
  const left = (w: number) => Math.max(0, Math.min(plotRight + 2, canvasW - w));
  if (left(boxW) + ink <= canvasW + CLIP_SLACK) return { boxW, scale: gapScale, inks };
  const cap = canvasW * 0.4;
  if (ink + 2 <= cap) return { boxW: Math.max(boxW, Math.ceil(ink) + 2), scale: gapScale, inks };
  const scale = (gapScale * (cap - 2)) / ink;
  return fs * 0.9 * scale >= MIN_LABEL_FS ? { boxW: cap, scale, inks: inksAt(scale) } : { boxW, scale: 0, inks };
}

/**
 * The secondary value axis of a combo: its own scale over the line series, and the strip of
 * tick numbers that labels it. Returns the value→coordinate map the lines are drawn with and
 * the strip's text nodes — `obstacles` being what the base chart has drawn already, which the
 * strip yields to.
 *
 * Gutter is not reserved for the strip (`secondaryStripRoom` makes one only where the numbers
 * would be cut), so each tick keeps its gridline and loses its number rather than land on
 * something the base chart drew first.
 */
export function secondaryAxis(
  cfg: ChartConfig,
  style: ChartStyle,
  anchors: LayoutAnchors,
  obstacles: readonly SceneNode[],
  lineMin: number,
  lineMax: number,
): { toY: (v: number) => number; nodes: SceneNode[] } {
  const H = !!cfg.horizontal;
  const fs = style.fontSize;
  // Span down to any negative line value, not just up from 0 — anchoring the
  // secondary axis at 0 mapped a negative point below the plot floor. For an
  // all-positive line min(0, lineMin) is 0, so the domain and mapping are
  // unchanged (byte-identical); only a negative overlay is rescued.
  //
  // The top is the line's own maximum (seeded 0, so `niceTicks(0, 0)` = [0, 1]
  // still guards an all-zero line). It was `Math.max(1, lineMax)`, which put a
  // line of fractions on a 0.0 / 0.5 / 1.0 strip — see the shared scale in `comboColumnConfig`.
  const ticks2 = niceTicks(Math.min(0, lineMin), lineMax, 5, tickStepFloor(lineNumberFormat(cfg)));
  const min2 = ticks2[0];
  const max2 = ticks2[ticks2.length - 1];
  const plot = anchors.plot;
  const lineToY = H
    ? (v: number) => plot.x + ((v - min2) / (max2 - min2 || 1)) * plot.w
    : (v: number) => plot.y + plot.h - ((v - min2) / (max2 - min2 || 1)) * plot.h;
  const fmt2 = resolveAxisFormat(ticks2, lineNumberFormat(cfg));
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
   * Tested against `obstacles` as it stands right now, which is exactly the base
   * chart plus the title. Anything drawn AFTER this point is the overlay's
   * own, and those are fitted against each other by the rules above.
   */
  const placedText = obstacles.filter((n): n is TextNode => n.kind === "text" && !!String(n.text).trim()).map(tightBox);
  const landsOnSomething = (x: number, y: number, w: number, h: number) =>
    placedText.some((b) => x < b.x + b.w && b.x < x + w && y < b.y + b.h && b.y < y + h);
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
  const stripShift =
    H && tickScale2 > 0 ? sidewaysStripShift(ticks2.map(lineToY), inks, boxW, fs * 1.7 * tickScale2, cfg.width) : 0;
  const nodes: SceneNode[] = [];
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
  return { toY: lineToY, nodes };
}
