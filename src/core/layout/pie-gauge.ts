import type { ChartConfig, ChartStyle, Decorations } from "../types";
import { polar, textWidth, type SceneNode, type TextNode } from "../scene";
import { formatNumber, resolveFormat } from "../format";
import { MIN_LABEL_FS, READABLE_FS, footnoteH, titleHeight, titleInkBottom, titleNode } from "./frame";
import type { LayoutResult } from "./column";
import { seriesColor } from "../style";
import {
  clearDrawnLabels,
  fitSliceLabel,
  isRightHalf,
  leaderNode,
  neighbourBudget,
  ringAnchors,
  sliceLabeller,
  type RingLabel,
} from "./pie-labels";

/**
 * Where a gauge's slice labels sit, in multiples of the chart font: the centre of
 * a label is `GAUGE_LABEL_OUT` outside the arc, and its box is
 * `GAUGE_LABEL_BOX` tall. A label for a slice at the very top is therefore
 * `OUT + BOX / 2` above the arc's peak, and one at the flat side hangs
 * `BOX / 2` below the centre line — the two bands the layout reserves.
 */
const GAUGE_LABEL_OUT = 0.8;
const GAUGE_LABEL_BOX = 1.5;
/** The most of the frame the slice names may take beside a semi gauge: the arc gets the rest. */
const GAUGE_MARGIN_SHARE = 0.3;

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
  // Capped, so one long name does not squeeze the arc to its floor: the name is fitted to the room beside it, as below.
  const sideMargin = decor.segmentLabels
    ? Math.max(
        fs * 3,
        Math.min(
          cfg.width * GAUGE_MARGIN_SHARE,
          values.reduce((m, v, c) => Math.max(m, textWidth(labelFor(v, c), fs) + 4), 0) + fs * 0.8,
        ),
      )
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
  const rMax = banded ? Math.min(availH * 0.82, availH - band - hang) : Math.min(availH * 0.82, availH - band);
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

/** One slice's leader and name, and what the pairwise pass needs to draw the name again smaller. */
interface GaugeLabel {
  leader: SceneNode;
  node: TextNode;
  ring: RingLabel;
}

/**
 * One slice's leader and name, or null when the name cannot be placed — in which
 * case NEITHER is drawn: a leader that points at nothing is a stub on the slide.
 *
 * FITTED TO THE ROOM BESIDE IT, then cut, then dropped.
 *
 * A label runs away from the arc, so the room it has is the frame's edge on its
 * own side: the rest of the width is the arc's. It was clamped into the frame
 * instead, and a clamp cannot place a box wider than the room. It slid the label
 * back over the arc, and a left name and a right name that were each too wide
 * slid across the middle and were drawn through each other. Now the name is
 * shrunk to that room, to the readable size, and below it the NAME is cut with an
 * ellipsis and the percentage kept; it goes only if not even that fits — so a
 * left label stays left of the middle and a right one right of it, and the sides
 * never meet. The margin that sizes the arc is measured to make this room; it
 * only falls short on a chart too narrow to hold the names at all.
 *
 * The same shrink-then-drop is asked vertically: a short chart's band between the
 * title and the foot may be shorter than a label's box.
 */
function gaugeSliceLabel(
  cfg: ChartConfig,
  style: ChartStyle,
  frame: GaugeFrame,
  totalBox: GaugeTotal["box"],
  label: string,
  /** The label at size `f` in `room`: whole, or with the name cut short and the number kept; "" where not even that fits. */
  fit: (f: number, room: number) => string,
  mid: number,
  /** The neighbour budget: the largest the label may be, or null when it is dropped. */
  budget: number | null,
  name: number,
  v: number,
): GaugeLabel | null {
  const fs = style.fontSize;
  const { cx, cy, r } = frame;
  const p = polar(cx, cy, r + fs * GAUGE_LABEL_OUT, mid);
  // Starts from the neighbour budget rather than the chart font, then the
  // frame fit below narrows it further if the chart is also too narrow.
  if (budget == null) return null;
  const rightHalf = isRightHalf(mid);
  const room = (rightHalf ? cfg.width - p.x : p.x) - 4;
  const top = titleInkBottom(cfg, style);
  let lf = Math.min(budget, (cfg.height - top) / GAUGE_LABEL_BOX);
  const readable = Math.min(READABLE_FS, lf);
  while (lf > readable && textWidth(label, lf) > room) lf = Math.max(readable, lf - 0.5);
  const shown = fit(lf, room);
  if (lf < MIN_LABEL_FS || !shown) return null;
  const w = textWidth(shown, lf) + 4;
  // Both ends held inside the chart, exactly as the pie's own leaders are: a
  // pointer that is a little shorter still points.
  const leader = leaderNode(cfg, style, cx, cy, r + 1, r + fs * 0.65, mid, `leader-${name}`);
  const lx = rightHalf ? p.x : p.x - w;
  // Clamped vertically. A slice ending near the gauge's flat side puts its label
  // level with the centre line, and on a short chart the centre line is close
  // enough to the foot that the box hangs below it; a slice near the top puts it
  // above the arc's peak, in the title's band. Held between the title's ink and
  // the foot — the fit above made sure there is a box's height between them.
  const ly = Math.max(top, Math.min(cfg.height - lf * GAUGE_LABEL_BOX, p.y - lf * (GAUGE_LABEL_BOX / 2)));
  // THE CENTRE TOTAL WINS. Its box is clamped into the chart too, and on a
  // short gauge that carries it down into this band. It is the headline; a slice
  // name is one wedge's, and it goes with its leader (an orphaned stub is worse
  // than no pointer).
  if (
    lx < totalBox.x + totalBox.w &&
    totalBox.x < lx + w &&
    ly < totalBox.y + totalBox.h &&
    totalBox.y < ly + lf * GAUGE_LABEL_BOX
  )
    return null;
  const node: TextNode = {
    kind: "text",
    x: lx,
    y: ly,
    w,
    h: lf * GAUGE_LABEL_BOX,
    text: shown,
    fontSize: lf,
    color: style.text,
    align: rightHalf ? "left" : "right",
    valign: "middle",
    name: `label-${name}`,
  };
  const ring: RingLabel = {
    node,
    text: label,
    clip: fit,
    inside: false,
    rightHalf,
    px: p.x,
    cy: ly + (lf * GAUGE_LABEL_BOX) / 2,
    room,
    v,
  };
  return { leader, node, ring };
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

  const ringLabels: RingLabel[] = [];
  let angle = 270; // start at 9 o'clock, sweep clockwise over the top to 3 o'clock
  values.forEach((v, c) => {
    const span = (v / denom) * 180;
    if (span <= 0) return;
    const fill = seriesColor(style, c, data.series[0]?.colors?.[c]);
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
    if (decor.segmentLabels) {
      const fit = (f: number, room: number) =>
        fitSliceLabel(decor, data.categories[c], (n) => labelText(v, n), f, room);
      const l = gaugeSliceLabel(
        cfg,
        style,
        frame,
        centre.box,
        sliceLabel(v, c),
        fit,
        angle + span / 2,
        gaugeFs[c],
        c,
        v,
      );
      if (l) {
        nodes.push(l.leader, l.node);
        ringLabels.push(l.ring);
      }
    }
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
    // Checked again where the labels are drawn, as the ring's are: a label that
    // was clamped is not where the neighbour budget judged it.
    nodes: clearDrawnLabels(nodes, ringLabels, cfg.width),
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
