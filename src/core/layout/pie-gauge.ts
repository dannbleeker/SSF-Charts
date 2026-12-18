import type { ChartConfig, ChartStyle, Decorations } from "../types";
import { polar, textWidth, type SceneNode } from "../scene";
import { formatNumber, resolveFormat } from "../format";
import { MIN_LABEL_FS, footnoteH, titleHeight, titleInkBottom, titleNode } from "./frame";
import type { LayoutResult } from "./column";
import { isRightHalf, leaderNode, neighbourBudget, ringAnchors, sliceLabeller } from "./pie-labels";

/**
 * Where a gauge's slice labels sit, in multiples of the chart font: the centre of
 * a label is `GAUGE_LABEL_OUT` outside the arc, and its box is
 * `GAUGE_LABEL_BOX` tall. A label for a slice at the very top is therefore
 * `OUT + BOX / 2` above the arc's peak, and one at the flat side hangs
 * `BOX / 2` below the centre line — the two bands the layout reserves.
 */
const GAUGE_LABEL_OUT = 0.8;
const GAUGE_LABEL_BOX = 1.5;

/**
 * How big each slice label may be, given the one next to it. `null` drops it.
 *
 * The gauge is a doughnut drawn over half a circle, and its labels crowd for
 * exactly the reason the full pie's outside labels did — 46 pairs of `label`
 * on `label` in the sweep, the same shape and the same cause. It never got the
 * fix the pie had because `layoutGauge` is a separate function that leaves
 * before any of that code runs.
 *
 * Same rule, then (`neighbourBudget`): SHRINK, THEN DROP, and nothing moves.
 * "Nothing moves" is true because the label band (`GAUGE_LABEL_OUT`) keeps the
 * vertical clamp from engaging: a clamped label is not where this compared it.
 * The divisor is the gauge's 1.5, not the pie's 1.25: a gauge label's box is
 * `lf * 1.5` tall where an outside pie label's is 1.25.
 */
function gaugeLabelSizes(
  values: number[],
  denom: number,
  cx: number,
  cy: number,
  r: number,
  fs: number,
  enabled: boolean,
): (number | null)[] {
  if (!enabled) return values.map(() => null);
  return neighbourBudget(ringAnchors(values, denom, 180, 270, cx, cy, r + fs * GAUGE_LABEL_OUT), fs, GAUGE_LABEL_BOX);
}

/** The arc's centre and radii. */
interface GaugeFrame {
  cx: number;
  /** Centre line: the arc's flat side. */
  cy: number;
  r: number;
  innerR: number;
}

/**
 * The gauge's arc, fitted so the labels around it have somewhere to sit.
 *
 * The side margin has to hold the LABELS. `fs * 3` is 30pt at the default
 * font, and "Others 12%" is 58 — so the outer labels of the shipped showcase
 * gauge ran 32pt past the right edge of the slide. Measure the widest label
 * and reserve that, never less than the old guess (so a gauge whose labels
 * are short is unchanged).
 */
function gaugeFrame(
  cfg: ChartConfig,
  style: ChartStyle,
  decor: Decorations,
  values: number[],
  labelFor: (v: number, c: number) => string,
): GaugeFrame {
  const fs = style.fontSize;
  const titleH = titleHeight(cfg, style);
  const footH = footnoteH(cfg, style, decor);
  const availH = cfg.height - titleH - footH;
  const cx = cfg.width / 2;
  const sideMargin = decor.segmentLabels
    ? Math.max(fs * 3, values.reduce((m, v, c) => Math.max(m, textWidth(labelFor(v, c), fs) + 4), 0) + fs * 0.8)
    : fs * 3;
  /**
   * THE LABEL BAND. A label for a slice near the top is centred `GAUGE_LABEL_OUT`
   * outside the arc, so on an untitled gauge it started above y=0, was clamped
   * onto the arc, and two such labels were clamped onto each other. The arc now
   * starts below a band tall enough for a full-size label, and stops short of the
   * foot by the half a label that hangs below the flat side — so no label needs
   * the vertical clamp. A gauge with no slice labels needs neither and keeps
   * its old `fs * 0.3` and its old height, and so does one too short to pay for
   * the band and still leave the arc its 20pt floor — it is still a gauge, and
   * its labels are clamped as they always were.
   */
  const hang = fs * (GAUGE_LABEL_BOX / 2);
  const fullBand = fs * GAUGE_LABEL_OUT + hang;
  const banded = !!decor.segmentLabels && availH - fullBand - hang >= 20;
  const band = banded ? fullBand : fs * 0.3;
  const rMax = banded ? Math.min(availH * 0.82, availH - band - hang) : availH * 0.82;
  const r = Math.max(20, Math.min(cfg.width / 2 - sideMargin, rMax));
  const cy = titleH + r + band; // arc peak below the label band, flat side at cy
  return { cx, cy, r, innerR: r * 0.58 };
}

/** The big total's font size and box, which both the labels and the node itself are placed against. */
interface GaugeTotal {
  fontSize: number;
  height: number;
  box: { x: number; y: number; w: number; h: number };
}

/**
 * Where the big centre total will land, computed BEFORE the labels are placed.
 *
 * The note at its own push says "the centre is empty by construction so there
 * is nothing for it to land on". That is true of the centre and not of the
 * BOX: the total is clamped to stay inside the chart, and on a short gauge the
 * clamp carries it down into the band the slice labels use. 58 pairs of
 * `label` on `gauge-total` in the variant sweep — a number the gauge exists to
 * show, with a category name printed through it.
 *
 * The total wins, which is the same verdict its own note reaches for a
 * different reason. It is the headline; a slice label is a name for one wedge,
 * and the leader line still points at that wedge whether or not the name is
 * beside it.
 *
 * FITTED TO THE ARC IT SITS IN, which it was not.
 *
 * The box is `r * 2` wide and the text was always `fs * 1.7`, so on a small
 * gauge the number is drawn WIDER than its own box — centred, it then spills
 * equally off both sides. At 160x120 and an 18pt font that is a 30.6pt number
 * in a 40pt box, reaching 22pt to the left of where the box starts and onto
 * the slice label there. A box-to-box check cannot see it, which is how it
 * survived the check that was written for exactly this collision.
 *
 * Measured BOLD, because it is drawn bold. The first version asked `textWidth`
 * for the plain width and came out 2% short — enough that an 80x60 gauge still
 * had a 40.8pt number in a 40pt box and the test written for this caught it.
 *
 * Shrunk, not dropped, and not clamped either: the note at the push below is
 * right that this is the number the gauge exists to show. It stays as large as
 * the arc can hold it. Below the legibility floor there is nothing sensible
 * left to do, so the floor wins and the number is small but present — a gauge
 * with no total is not a gauge.
 */
function gaugeTotal(cfg: ChartConfig, style: ChartStyle, frame: GaugeFrame, text: string): GaugeTotal {
  const fs = style.fontSize;
  const { cx, cy, r } = frame;
  const fontSize = Math.max(MIN_LABEL_FS, Math.min(fs * 1.7, (r * 2 - 2) / Math.max(1, textWidth(text, 1, true))));
  const height = (fs * 2 * fontSize) / (fs * 1.7);
  return {
    fontSize,
    height,
    box: { x: cx - r, y: Math.max(0, Math.min(cy - fontSize, cfg.height - height)), w: r * 2, h: height },
  };
}

/**
 * One slice's leader and, if it can be placed, its name — as the nodes to add after the wedge.
 *
 * FITTED TO THE CHART, then dropped.
 *
 * The x below is clamped into the frame, and a clamp cannot place a box
 * wider than the frame: `Math.min(cfg.width - w, …)` goes negative, the
 * `Math.max(0, …)` pins it to the left edge, and the label runs off the
 * right — 60.6pt past a 60x300 gauge, 40.6pt past an 80x60 one. The side
 * margin sizes the arc so the labels fit, but it cannot make room
 * that a 60-point-wide chart does not have.
 *
 * Same shrink-then-drop as every other label here: a gauge with no room
 * for its legends is still a gauge, and its total is drawn in the middle.
 */
function gaugeSliceLabel(
  cfg: ChartConfig,
  style: ChartStyle,
  frame: GaugeFrame,
  totalBox: GaugeTotal["box"],
  label: string,
  mid: number,
  /** The neighbour budget: the largest the label may be, or null when it is dropped. */
  budget: number | null,
  name: number,
): SceneNode[] {
  const fs = style.fontSize;
  const { cx, cy, r } = frame;
  const p = polar(cx, cy, r + fs * GAUGE_LABEL_OUT, mid);
  // Starts from the neighbour budget rather than the chart font, then the
  // frame fit below narrows it further if the chart is also too narrow.
  if (budget == null) return [];
  let lf = budget;
  while (lf > MIN_LABEL_FS && textWidth(label, lf) + 4 > cfg.width) lf -= 0.5;
  if (textWidth(label, lf) + 4 > cfg.width) return [];
  const w = textWidth(label, lf) + 4;
  const rightHalf = isRightHalf(mid);
  // Both ends held inside the chart, exactly as the pie's own leaders are: a
  // pointer that is a little shorter still points.
  const leader = leaderNode(cfg, style, cx, cy, r + 1, r + fs * 0.65, mid, `leader-${name}`);
  // Clamped as a floor: the margin above sizes the arc so the labels fit,
  // but on a chart too narrow to hold them at all the arc bottoms out at
  // its 20pt minimum and the label would still leave the canvas.
  const lx = Math.max(0, Math.min(cfg.width - w, rightHalf ? p.x : p.x - w));
  // Clamped vertically too. A slice ending near the gauge's flat side puts
  // its label level with the centre line, and on a short chart the centre
  // line is close enough to the foot that the box hangs 6pt below it. The
  // leader above says which slice this names, so a label nudged up off the
  // edge still reads as that slice's.
  // CLEAR OF THE TITLE, not merely on the canvas — the fourth time this
  // engine has clamped a label to y=0 and found the title already there. A
  // slice near the top of the arc puts its label above the arc's peak, and on
  // a short gauge `Math.max(0, …)` pinned it into the title's band: 16 pairs
  // in the variant sweep, every one of them a gauge.
  //
  // Moved rather than dropped, because the leader line is already drawn and
  // still points at the wedge — a label a few points lower still reads as
  // that slice's, which is the same argument the vertical clamp below makes.
  const ly = Math.max(
    titleInkBottom(cfg, style),
    Math.min(cfg.height - lf * GAUGE_LABEL_BOX, p.y - lf * (GAUGE_LABEL_BOX / 2)),
  );
  // THE CENTRE TOTAL WINS. Its box is clamped into the chart too, and on a
  // short gauge that carries it down into this band. The leader line is
  // already drawn and still points at the wedge, so what is lost is a name,
  // not the identification.
  if (
    lx < totalBox.x + totalBox.w &&
    totalBox.x < lx + w &&
    ly < totalBox.y + totalBox.h &&
    totalBox.y < ly + lf * GAUGE_LABEL_BOX
  )
    return [leader];
  return [
    leader,
    {
      kind: "text",
      x: lx,
      y: ly,
      w,
      h: lf * GAUGE_LABEL_BOX,
      text: label,
      fontSize: lf,
      color: style.text,
      align: rightHalf ? "left" : "right",
      valign: "middle",
      name: `label-${name}`,
    },
  ];
}

/**
 * Semi-circle gauge (half doughnut): categories fill a 180° arc across the top
 * (9 o'clock → 12 → 3 o'clock), with a big total in the open centre. A
 * scorecard staple.
 */
export function layoutGauge(
  cfg: ChartConfig,
  style: ChartStyle,
  decor: Decorations,
  values: number[],
  total: number,
  fmt: ReturnType<typeof resolveFormat>,
): LayoutResult {
  const { data } = cfg;
  const fs = style.fontSize;
  const denom = total || 1;
  /** The label each slice will get, so the margin can be measured rather than guessed. */
  const labelText = sliceLabeller(cfg, decor, fmt, denom);
  const sliceLabel = (v: number, c: number) => labelText(v, data.categories[c]);
  const frame = gaugeFrame(cfg, style, decor, values, sliceLabel);
  const { cx, cy, r, innerR } = frame;

  const nodes: SceneNode[] = [];
  const titleN = titleNode(cfg, style);
  if (titleN) nodes.push(titleN);

  const totalText = formatNumber(total, fmt);
  const centre = gaugeTotal(cfg, style, frame, totalText);
  const gaugeFs = gaugeLabelSizes(values, denom, cx, cy, r, fs, !!decor.segmentLabels);

  let angle = 270; // start at 9 o'clock, sweep clockwise over the top to 3 o'clock
  values.forEach((v, c) => {
    const span = (v / denom) * 180;
    if (span <= 0) return;
    const fill = data.series[0]?.colors?.[c] ?? style.palette[c % style.palette.length];
    const a0 = ((angle % 360) + 360) % 360;
    nodes.push({
      kind: "wedge",
      cx,
      cy,
      r,
      innerR,
      startAngle: a0,
      endAngle: a0 + span,
      fill,
      stroke: style.background,
      strokeWidth: 1,
      name: `slice-${c}`,
    });
    if (decor.segmentLabels)
      nodes.push(...gaugeSliceLabel(cfg, style, frame, centre.box, sliceLabel(v, c), angle + span / 2, gaugeFs[c], c));
    angle += span;
  });
  // Big total in the open centre of the arc.
  // Computed with the label budget above, so the box the labels were checked
  // against is the box that is drawn. Two copies of this arithmetic is how a
  // collision check comes to guard a rectangle nothing occupies.
  nodes.push({
    kind: "text",
    x: cx - r,
    // HELD INSIDE THE CHART. Hung from the centre line it is `fs * 1.7` tall at
    // a font of the same size, so on a 60pt gauge at 18pt the box ends 5pt below
    // the chart. Clamped rather than shrunk or dropped: this is the number the
    // gauge exists to show, the centre is empty by construction so there is
    // nothing for it to land on, and a gauge whose own total is a few points
    // higher than the centre line still reads as that total.
    y: centre.box.y,
    w: r * 2,
    h: centre.height,
    text: totalText,
    fontSize: centre.fontSize,
    bold: true,
    color: style.text,
    align: "center",
    valign: "middle",
    name: "gauge-total",
  });

  return {
    nodes,
    anchors: {
      categoryX: values.map(() => cx),
      categoryWidth: values.map(() => r),
      columnTop: values.map(() => cy - r),
      columnValue: values,
      baselineY: cy,
      plot: { x: cx - r, y: cy - r, w: r * 2, h: r },
    },
  };
}
