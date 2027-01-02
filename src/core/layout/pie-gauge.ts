import type { ChartConfig, ChartStyle, Decorations } from "../types";
import { polar, textWidth, type LineNode, type SceneNode, type TextNode } from "../scene";
import { formatNumber, resolveFormat } from "../format";
import { MIN_LABEL_FS, READABLE_FS, footnoteH, titleHeight, titleInkBottom, titleNode } from "./frame";
import type { LayoutResult } from "./column";
import { anyColumnHasData } from "./totals";
import { seriesColor } from "../style";
import { dropSpeckLeaders, trimLeadersAtLabels } from "./pie-leaders";
import {
  clearDrawnLabels,
  fitSliceLabel,
  isRightHalf,
  leaderNode,
  neighbourBudget,
  ringAnchors,
  sliceLabelMoreEm,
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
 * How big each slice label may be, given the one next to it. `null` drops it. The gauge is a doughnut over half a
 * circle, whose labels crowd as the full pie's outside labels do, and `layoutGauge` leaves before the pie's fix runs.
 * Same rule (`neighbourBudget`): SHRINK, THEN DROP, and nothing moves, which holds because the label band
 * (`GAUGE_LABEL_OUT`) keeps the vertical clamp from engaging. The divisor is the gauge's 1.5 (a gauge label's box is
 * `lf * 1.5` tall), not the pie's 1.25.
 */
function gaugeLabelSizes(
  values: number[],
  denom: number,
  cx: number,
  cy: number,
  r: number,
  fs: number,
  enabled: boolean,
  /** How far beyond one line a slice's label stands, in its font sizes (`sliceLabelMoreEm`). */
  more: number,
): (number | null)[] {
  if (!enabled) return values.map(() => null);
  const ring = ringAnchors(values, denom, 180, 270, cx, cy, r + fs * (GAUGE_LABEL_OUT + more / 2));
  return neighbourBudget(ring, fs, GAUGE_LABEL_BOX + more);
}

/** The arc's centre and radii. */
interface GaugeFrame {
  cx: number;
  /** Centre line: the arc's flat side. */
  cy: number;
  r: number;
  innerR: number;
  /** How far beyond one line a slice's label stands, in its font sizes. */
  more: number;
}

/**
 * The gauge's arc, fitted so the labels around it have somewhere to sit. The side margin has to hold the LABELS: the
 * widest is measured and reserved, never less than `fs * 3`.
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
   * THE LABEL BAND. A label for a slice near the top is centred `GAUGE_LABEL_OUT` outside the arc, so the arc starts
   * below a band tall enough for a full-size label and stops short of the foot by the half a label that hangs below
   * the flat side, and no label needs the vertical clamp. A gauge with no slice labels needs neither and keeps
   * `fs * 0.3`, and so does one too short to pay for the band and still leave the arc its 20pt floor.
   */
  const more = sliceLabelMoreEm(cfg, decor);
  const hang = fs * ((GAUGE_LABEL_BOX + more) / 2);
  const fullBand = fs * (GAUGE_LABEL_OUT + more / 2) + hang;
  const banded = !!decor.segmentLabels && availH - fullBand - hang >= 20;
  const band = banded ? fullBand : fs * 0.3;
  const rMax = banded ? Math.min(availH * 0.82, availH - band - hang) : Math.min(availH * 0.82, availH - band);
  const r = Math.max(20, Math.min(cfg.width / 2 - sideMargin, rMax));
  const cy = titleH + r + band; // arc peak below the label band, flat side at cy
  return { cx, cy, r, innerR: r * 0.58, more };
}

/** The big total's font size and box, which both the labels and the node itself are placed against. */
interface GaugeTotal {
  fontSize: number;
  height: number;
  box: { x: number; y: number; w: number; h: number };
}

/**
 * Where the big centre total will land, computed BEFORE the labels are placed: its box is clamped to stay inside the
 * chart, and on a short gauge the clamp carries it down into the band the slice labels use. The total wins, being the
 * headline; a slice label names one wedge, and its leader still points at that wedge.
 *
 * FITTED TO THE HOLE IT SITS IN (measured BOLD, as drawn), as a doughnut's is, or a long number runs across the ring. Never dropped, and below the
 * legibility floor the floor wins: a gauge with no total is not a gauge.
 */
function gaugeTotal(cfg: ChartConfig, style: ChartStyle, frame: GaugeFrame, text: string): GaugeTotal {
  const fs = style.fontSize;
  const { cx, cy, r, innerR } = frame;
  const fontSize = Math.max(
    MIN_LABEL_FS,
    Math.min(fs * 1.7, (innerR * 2 * 0.9) / Math.max(1, textWidth(text, 1, true))),
  );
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
 * One slice's leader and name, or null when the name cannot be placed, in which case NEITHER is drawn: a leader that
 * points at nothing is a stub on the slide.
 *
 * FITTED TO THE ROOM BESIDE IT, then cut, then dropped. A label runs away from the arc, so its room is the frame's
 * edge on its own side (the rest of the width is the arc's); a clamp cannot place a box wider than the room, and would
 * slide a left and a right name across the middle and through each other. The name shrinks to that room down to the
 * readable size, then the NAME is cut with an ellipsis and the percentage kept, and it goes only if not even that
 * fits. The same shrink-then-drop is asked vertically.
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
  const { cx, cy, r, more } = frame;
  const box = GAUGE_LABEL_BOX + more;
  const p = polar(cx, cy, r + fs * (GAUGE_LABEL_OUT + more / 2), mid);
  // Starts from the neighbour budget rather than the chart font; the frame fit below narrows it further.
  if (budget == null) return null;
  const rightHalf = isRightHalf(mid);
  const room = (rightHalf ? cfg.width - p.x : p.x) - 4;
  const top = titleInkBottom(cfg, style);
  let lf = Math.min(budget, (cfg.height - top) / box);
  const readable = Math.min(READABLE_FS, lf);
  while (lf > readable && textWidth(label, lf) > room) lf = Math.max(readable, lf - 0.5);
  const shown = fit(lf, room);
  if (lf < MIN_LABEL_FS || !shown) return null;
  const w = textWidth(shown, lf) + 4;
  // Both ends held inside the chart, exactly as the pie's own leaders are: a
  // pointer that is a little shorter still points.
  const leader = leaderNode(cfg, style, cx, cy, r + 1, r + fs * 0.65, mid, `leader-${name}`);
  const lx = rightHalf ? p.x : p.x - w;
  // Clamped vertically between the title's ink and the foot (the fit above made sure there is a box's height between
  // them): a slice near the flat side would hang below a short chart, one near the top would sit in the title's band.
  const ly = Math.max(top, Math.min(cfg.height - lf * box, p.y - lf * (box / 2)));
  // THE CENTRE TOTAL WINS. Its box is clamped into the chart too, and on a short gauge that carries it down into this
  // band. A slice name goes with its leader (an orphaned stub is worse than no pointer).
  if (lx < totalBox.x + totalBox.w && totalBox.x < lx + w && ly < totalBox.y + totalBox.h && totalBox.y < ly + lf * box)
    return null;
  const node: TextNode = {
    kind: "text",
    x: lx,
    y: ly,
    w,
    h: lf * box,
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
    cy: ly + (lf * box) / 2,
    room,
    v,
  };
  // As the pie's: the leader stops short of its own label, which one at twelve o'clock stands across.
  trimLeadersAtLabels([leader as LineNode], [node]);
  return { leader, node, ring };
}

/**
 * Semi-circle gauge (half doughnut): categories fill a 180° arc across the top (9 o'clock → 12 → 3 o'clock), with a
 * big total in the open centre.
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
  const gaugeFs = gaugeLabelSizes(values, denom, cx, cy, r, fs, !!decor.segmentLabels, frame.more);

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
  // Big total in the open centre of the arc, computed with the label budget so the box the labels were checked against
  // is the box that is drawn.
  const totalN: TextNode = {
    kind: "text",
    x: cx - r,
    // HELD INSIDE THE CHART: clamped rather than shrunk or dropped, being the number the gauge exists to show, and the
    // centre is empty by construction.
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
  };
  if (anyColumnHasData(data.series.slice(0, 1), data.categories.length)) nodes.push(totalN);
  dropSpeckLeaders(nodes);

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
