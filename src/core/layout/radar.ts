import type { ChartConfig, ChartStyle, Decorations, NumberFormat, Series } from "../types";
import { ellipsize, polar, textWidth, type SceneNode } from "../scene";
import { formatNumber, niceTicks, resolveAxisFormat, tickStepFloor } from "../format";
import { seriesColor } from "../style";
import { bandFontSize, fitPlot, footnoteH, legendRowCount, titleHeight, titleNode } from "./frame";
import { legendRow, type LayoutResult, type LegendEntry } from "./column";
import { columnPositiveTotal } from "./totals";
import { maxOf, minOf, pushAll } from "../agg";
import { checkNodeBudget } from "../node-budget";
import { segmentHitsBox, tightBox, type Box } from "../collide";

/**
 * Smallest a perimeter name may be drawn before it is dropped instead.
 *
 * The same 5pt the pie's labels use, and for the same reason: below it the text
 * is present without being readable, which costs the reader a glance and gives
 * them nothing. Kept as a named constant so the two rings cannot drift apart.
 */
const PERIM_FLOOR_FS = 5;

/** The share of the frame a perimeter name may take beside the web: the heatmap's row-name bound. */
const PERIM_NAME_SHARE = 0.28;

/** The web's centre and radius, and what was reserved above it — shared by the radar and the radial bars. */
interface RadarWeb {
  titleH: number;
  /** Height of the legend band above the web (0 = dropped). */
  legendH: number;
  legendEntries: LegendEntry[];
  cx: number;
  cy: number;
  r: number;
  /** Whether the perimeter label ring has anywhere to be drawn. */
  ringFits: boolean;
}

/**
 * Fits the web between the title, the legend band and the footnote.
 */
function radarWeb(cfg: ChartConfig, style: ChartStyle, decor: Decorations, legendEntries: LegendEntry[]): RadarWeb {
  const { data } = cfg;
  const fs = style.fontSize;
  const titleH = titleHeight(cfg, style);
  const footH = footnoteH(cfg, style, decor);
  const legendRows =
    decor.seriesLabels && data.series.length > 1
      ? legendRowCount(
          legendEntries.map((e) => e.label),
          fs,
          0,
          cfg.width - 4,
        )
      : 0;
  // Zero when the band would not be ON the canvas. `legendH` both reserves the
  // strip and gates the draw (`if (legendH) …legendRow`), so one number keeps
  // the two in step — and it had no bound: two rows at a 32pt font want 102
  // points, so on a 300x60 chart the entries were drawn at y 68 and y 119,
  // wholly below the foot of the chart. Chrome that cannot be paid for is not
  // drawn, and the web itself is the chart.
  const legendH = titleH + legendRows * fs * 1.6 <= cfg.height ? legendRows * fs * 1.6 : 0;
  // Fitted so the web's CENTRE and RADIUS are both derived from a positive box:
  // on a frame too short for title + legend + footnote the raw height goes
  // negative, which put the centre below the bottom of the chart and the
  // perimeter label ring past it.
  const box = fitPlot(cfg, { x: 0, y: titleH + legendH, w: cfg.width, h: cfg.height - titleH - legendH - footH });
  const cx = box.x + box.w / 2;
  const cy = box.y + box.h / 2;
  // Perimeter labels need a margin around the web.
  // Bounded, so one long name does not shrink the web to a dot: it is cut to the same bound where it is drawn.
  const labelW = Math.max(
    0,
    maxOf(data.categories.map((c) => Math.min(textWidth(c, fs), cfg.width * PERIM_NAME_SHARE))),
  );
  // The vertical term already reserves `fs * 2` for the perimeter label ring,
  // so the web fits its frame — unless the 10pt floor overrides it, which on a
  // small frame is exactly when it does: at 120x90 the fit asks for ~8 and the
  // floor insists on 10, putting the bottom category label through the frame.
  // The floor yields to the frame, like the tilemap's tile floor: a small web is
  // still a web, one drawn past the edge is a label nobody can read. Unreachable
  // on any chart big enough to want it, so nothing of an ordinary size moves.
  // `fs * 2`: the ring sits `fs * 0.6` off the web and the label above it (or, at 180 degrees, below
  // it) is `1.4 * fs` tall. The `1.9` this was priced at left the top and bottom names 0.1 of a font
  // past the frame, 2.4pt at 24pt.
  const rWant = Math.min(box.w / 2 - labelW - fs, box.h / 2 - fs * 2);
  // The perimeter label ring is what `rWant` reserves room for on both axes. When
  // the floor has to override it the reservation is gone, so the ring no longer
  // has anywhere to be drawn — the bottom label sat 12pt past a 70pt frame. Drop
  // the ring rather than draw it off the chart: a web this small is a dot, and a
  // label nobody can read is worse than no label. Unreachable at any size that
  // wants a radar.
  return { titleH, legendH, legendEntries, cx, cy, r: Math.max(1, rWant), ringFits: rWant >= 1 };
}

/** The series legend row under the title (a no-op when the band was dropped). */
function radarLegendNodes(cfg: ChartConfig, style: ChartStyle, web: RadarWeb): SceneNode[] {
  return web.legendH ? legendRow(cfg, style, 0, web.titleH, { maxX: cfg.width - 4, entries: web.legendEntries }) : [];
}

/**
 * A perimeter label's box, anchored by which side of the web it sits on: `p` is
 * the anchor on the ring and `a` the label's angle in [0, 360). The name is cut to `PERIM_NAME_SHARE` of the frame
 * `frameW`; at the top and bottom spoke it is centred and takes half its width each side, so it may be twice that.
 */
function perimeterBox(p: { x: number; y: number }, a: number, name: string, size: number, frameW: number) {
  const centred = a < 10 || a > 350 || Math.abs(a - 180) < 10;
  const align: "center" | "left" | "right" = centred ? "center" : a < 180 ? "left" : "right";
  const text = ellipsize(name, size, false, frameW * PERIM_NAME_SHARE * (centred ? 2 : 1));
  const w = textWidth(text, size) + 4;
  return {
    x: align === "center" ? p.x - w / 2 : align === "left" ? p.x : p.x - w,
    y: p.y - (a < 10 || a > 350 ? size * 1.4 : Math.abs(a - 180) < 10 ? 0 : size * 0.7),
    w,
    h: size * 1.4,
    align,
    text,
  };
}

/** The same anchor/box rule as a node: a perimeter name at `size`, drawn in the chart's text colour. */
function perimeterLabelNode(
  p: { x: number; y: number },
  a: number,
  text: string,
  size: number,
  style: ChartStyle,
  name: string,
  frameW: number,
): SceneNode {
  const b = perimeterBox(p, a, text, size, frameW);
  return {
    kind: "text",
    x: b.x,
    y: b.y,
    w: b.w,
    h: b.h,
    text: b.text,
    fontSize: size,
    color: style.text,
    align: b.align,
    valign: "middle",
    name,
  };
}

/** Where each point of the web sits in angle: the first spoke at 12 o'clock, clockwise. */
const spokeAngle = (n: number) => (c: number) => (360 / Math.max(1, n)) * c;

/**
 * How big each perimeter name may be, given the ones beside it. `null` drops it.
 *
 * They sit on a ring, one per spoke, so the room each has is the SEPARATION
 * between adjacent spokes at the radius they sit on — and none was fitted to
 * it, so on a web whose font is large relative to its size adjacent names were
 * drawn over each other. Bound by that separation, the same way the ring ticks
 * are bound by their ring gap. Last resort: on any web whose names already clear
 * each other this is `fs`, which is every radar at an ordinary size.
 *
 * The room a perimeter label has is the chord between two neighbouring spokes
 * — but with a SINGLE category there is no neighbour, and `sin(PI / 1)` is
 * zero, so the one formula that should have been unconstrained produced a
 * font of zero. One spoke gets the chart font; two or more get the chord.
 *
 * `perimFs` bounds every name by the CHORD between two spokes, which is
 * the room a label has along the ring. It is not the room it has where the
 * ring runs horizontally: near the top and the bottom two adjacent names sit
 * almost side by side, and what limits them there is their WIDTH, which the
 * chord never looked at. A 24-spoke web drew `category-9` over `category-10`
 * for exactly that reason — the last of the "24 categories" family, after the
 * pie's outside labels were fixed the same way. Across the frame sweep: 96
 * overlapping pairs before, none after, and 236 of 288 names still drawn.
 *
 * SHRINK, THEN DROP, and nothing moves. The alternative — nudging labels apart
 * — puts a name beside the wrong spoke, which on a web is not a cosmetic loss:
 * the whole chart is read by which axis a point sits on. A name that leaves is
 * a name the reader looks up in the legend; a name that lies is worse than no
 * name at all.
 *
 * ONLY THE TWO ADJACENT SPOKES, and that was tested rather than assumed. An
 * all-pairs version was written first, on the worry that a wide name near the
 * top reaches past its neighbour to the one beyond. It changed no answer: a
 * search over 3,024 combinations — spoke counts 8 to 60, name lengths 1 to 40
 * characters, eight frames, six fonts — found not one overlap that the
 * neighbour check missed. Yielding to the neighbour already costs enough size
 * to clear everything past it. The general check was kept for one commit, cost
 * a spoke-count cap to bound its quadratic, and justified neither.
 *
 * Neighbours are measured at the SAME size, because an even ring shrinks
 * uniformly where it shrinks at all.
 */
function perimeterSizes(
  cfg: ChartConfig,
  style: ChartStyle,
  web: RadarWeb,
  angleOf: (n: number) => (c: number) => number = spokeAngle,
): (number | null)[] {
  const { data } = cfg;
  const n = data.categories.length;
  const fs = style.fontSize;
  const { cx, cy, r } = web;
  const angle = angleOf(n);
  const perimFs = n <= 1 ? fs : bandFontSize(fs, 2 * (r + fs * 0.6) * Math.sin(Math.PI / Math.max(1, n)), 1.4);
  if (!web.ringFits || perimFs <= 0) return data.categories.map(() => null);
  /**
   * Where a perimeter label lands, at a given size. One source for the box the
   * crowding check measures and the box the node is drawn with, because two
   * copies of this arithmetic would drift and the check would then be measuring
   * a label the chart does not draw.
   *
   * The ANCHOR does not move with `size` — it is pinned at `r + fs * 0.6` off
   * the chart font — so shrinking a label pulls it in around its anchor rather
   * than sliding it along the ring. That is what makes shrinking safe here: a
   * label cannot travel to another spoke.
   */
  const boxAt = (c: number, size: number) =>
    perimeterBox(polar(cx, cy, r + fs * 0.6, angle(c)), angle(c) % 360, data.categories[c] ?? "", size, cfg.width);
  // OVERLAPPING AREA, not overlapping extent on both axes. The first version
  // asked for more than a point of intersection in x AND in y, which let a
  // sliver a third of a point wide and eight tall — plainly two names touching
  // — pass as clear. Four such pairs survived the whole pass. Area is also the
  // rule the frame gate measures overlaps by, and a layout that fits itself by
  // a different rule than the one it is checked against will always leave a
  // residue nobody can explain.
  const hits = (i: number, j: number, size: number) => {
    const a = boxAt(i, size);
    const b = boxAt(j, size);
    const w = Math.min(a.x + a.w, b.x + b.w) - Math.max(a.x, b.x);
    const h = Math.min(a.y + a.h, b.y + b.h) - Math.max(a.y, b.y);
    return w > 0 && h > 0 && w * h > 1;
  };
  return data.categories.map((_, c) => {
    if (n < 2) return perimFs;
    const before = (c - 1 + n) % n;
    const after = (c + 1) % n;
    let size = perimFs;
    while (size >= PERIM_FLOOR_FS && (hits(c, before, size) || hits(c, after, size))) size -= 0.5;
    return size >= PERIM_FLOOR_FS ? size : null;
  });
}

/** The value scale the rings are drawn on, clamped to its resolved domain. */
interface RadarScale {
  min: number;
  max: number;
  ticks: number[];
  fmt: NumberFormat;
  toR: (v: number) => number;
}

function radarScale(cfg: ChartConfig, r: number, stacked: boolean): RadarScale {
  const { data } = cfg;
  const spokeSum = data.categories.map((_, c) => columnPositiveTotal(data.series, c));
  const all = data.series.flatMap((s) => s.values.filter((v): v is number => v != null));
  // `all` is cells-scaled (series x categories) so it must be FOLDED, not spread —
  // a large grid overflows the argument list. `spokeSum` is category-scaled and safe.
  //
  // The auto domain is the data's own, anchored at 0 the way every column layout's
  // is — not floored at 1, and not pinned at 0 from below. `niceTicks(0, 0)` already
  // answers [0, 1], so an all-zero web has its guard, and the `1` floors that stood
  // here as well put any radar of fractions on a 0..1 web (rings 0.5 / 1.0 for data
  // of 0.2-0.4, against 20 / 40 for the same numbers x100). The lower bound was `0`
  // whatever the data held, so with no `scale` a NEGATIVE value was clamped by `toR`
  // onto the centre: -20, -5 and 0 drew at one point, and an all-negative series put
  // every vertex there under rings labelled 0.5 and 1.0. A stacked web only ever
  // stacks the positive parts (`columnPositiveTotal`), so its floor stays 0.
  const tickMax = stacked ? Math.max(0, maxOf(spokeSum)) : maxOf(all, 0);
  const tickMin = stacked ? 0 : minOf(all, 0);
  const rawTicks = niceTicks(
    Math.min(0, cfg.scale?.min ?? tickMin),
    cfg.scale?.max ?? tickMax,
    4,
    tickStepFloor(cfg.numberFormat),
  );
  const min = cfg.scale?.min ?? rawTicks[0];
  const max = cfg.scale?.max ?? rawTicks[rawTicks.length - 1];
  // Clamp to the RESOLVED domain, as valueScale does. niceTicks rounds outward
  // from the auto range while min/max come from cfg.scale, so a pinned scale
  // left rings mapped past the outer radius — a grid circle 25% outside the web
  // and its tick label off the top of the canvas.
  const ticks = rawTicks.filter((t) => t >= min - 1e-9 && t <= max + 1e-9);
  if (!ticks.length) ticks.push(max);
  const fmt = resolveAxisFormat(ticks, cfg.numberFormat);
  // Clamped at BOTH ends. It held values below `scale.min` on the centre and let
  // anything above `scale.max` run past the outer radius unbounded — and
  // `sampleConfig("radar")` ships `{min:0,max:5}`, so no bad scale has to be
  // typed: edit one datasheet cell from 4 to 8, as anyone would for a 1-10
  // maturity scale, and the vertex leaves the web and the canvas with no ring
  // anywhere near it. A web is a picture of a scale; a point outside it is not
  // on the scale.
  const toR = (v: number) => ((Math.min(max, Math.max(min, v)) - min) / (max - min || 1)) * r;
  return { min, max, ticks, fmt, toR };
}

/**
 * Concentric rings (polygons or circles). Per-spoke mode uses fraction rings with
 * no numeric labels (each spoke has its own scale); otherwise rings sit at the
 * value ticks and the 12 o'clock spoke is labelled.
 */
function ringNodes(
  cfg: ChartConfig,
  style: ChartStyle,
  decor: Decorations,
  web: RadarWeb,
  scale: RadarScale,
  perSpoke: boolean,
): SceneNode[] {
  const fs = style.fontSize;
  const { cx, cy, r } = web;
  const { min, ticks, fmt, toR } = scale;
  const angle = spokeAngle(cfg.data.categories.length);
  const nodes: SceneNode[] = [];
  const gridShape = decor.gridShape ?? "polygon";
  const rings = perSpoke
    ? [0.25, 0.5, 0.75, 1].map((f) => ({ rr: f * r, t: f }))
    : ticks.filter((t) => t > min).map((t) => ({ rr: toR(t), t }));
  /**
   * A ring's tick label is centred on that ring in a box `fs * 1.2` tall, so once
   * the font outgrows the gap BETWEEN rings the labels sit on top of each other
   * and the innermost one runs past the middle of the web and out of the chart —
   * 11.1pt past a 200x150 frame at a 32pt font. Bound by the ring gap, which is
   * the space each label actually has, and dropped below the same 5pt floor the
   * perimeter ring uses: a label nobody can read is not worth the web it covers.
   *
   * Last resort, like every other shrink here: at any font that already fits its
   * ring gap this is `fs * 0.85` and nothing moves.
   */
  //
  // Measured from the rings THEMSELVES, not as `r / rings.length`. That average
  // is not the gap: the rings drawn are the ticks above the minimum, so the
  // outermost radius is not one of them and the division overstated the space
  // by a quarter — 7.0 where the rings are 5.6 apart on a 120x90 web. The
  // labels were then fitted to a gap they did not have and drew through each
  // other at 8pt and at 14pt.
  const ringGap = rings.length > 1 ? minOf(rings.slice(1).map((x, i) => x.rr - rings[i].rr)) : r;
  const tickGap = Math.max(0, ringGap);
  const tickFs = Math.min(fs * 0.85, tickGap / 1.2);
  // The box is `fs * 1.2` for a font of `fs * 0.85` — deliberately taller than
  // the text — so the two must shrink TOGETHER or the label moves even when
  // nothing needed shrinking. Expressed as the ratio for that reason: it is
  // exactly 1 whenever the tick font is untouched, which is every radar at an
  // ordinary size, and the geometry is then byte-identical. Collapsing both onto
  // `tickFs` instead shifted every tick by 0.9pt and moved three showcase
  // slides, which is how this was caught.
  const tickScale = tickFs / (fs * 0.85);
  for (const { rr, t } of rings) {
    if (gridShape === "circle") {
      nodes.push({
        kind: "ellipse",
        cx,
        cy,
        rx: rr,
        ry: rr,
        fill: "none",
        stroke: style.gridline,
        strokeWidth: 0.75,
        name: `grid-${t}`,
      });
    } else {
      nodes.push({
        kind: "polygon",
        points: cfg.data.categories.map((_, c) => polar(cx, cy, rr, angle(c))),
        stroke: style.gridline,
        strokeWidth: 0.75,
        name: `grid-${t}`,
      });
    }
    if (!perSpoke && tickFs >= 5) {
      // Tick label on the 12 o'clock spoke only.
      nodes.push({
        kind: "text",
        x: cx + 3,
        y: cy - rr - fs * 0.6 * tickScale,
        w: fs * 3.4,
        h: fs * 1.2 * tickScale,
        text: formatNumber(t, fmt),
        fontSize: tickFs,
        color: style.mutedText,
        align: "left",
        valign: "middle",
        name: `tick-${t}`,
      });
    }
  }
  return nodes;
}

/**
 * One spoke per category, each followed by its perimeter name. A name is dropped
 * when the ring will not fit, and equally when the chord between two spokes cannot
 * carry a legible label — the same answer, from the same reasoning, for the two
 * ways the room can run out.
 */
function spokeNodes(cfg: ChartConfig, style: ChartStyle, web: RadarWeb, names: boolean, held: number): SceneNode[] {
  const { data } = cfg;
  const fs = style.fontSize;
  const { cx, cy, r } = web;
  const angle = spokeAngle(data.categories.length);
  const sizes = perimeterSizes(cfg, style, web);
  const nodes: SceneNode[] = [];
  data.categories.forEach((cat, c) => {
    checkNodeBudget(held + nodes.length, nodes);
    const end = polar(cx, cy, r, angle(c));
    nodes.push({
      kind: "line",
      x1: cx,
      y1: cy,
      x2: end.x,
      y2: end.y,
      stroke: style.gridline,
      strokeWidth: 0.75,
      name: `spoke-${c}`,
    });
    const size = sizes[c];
    if (!names || !web.ringFits || size == null) return;
    nodes.push(
      perimeterLabelNode(
        polar(cx, cy, r + fs * 0.6, angle(c)),
        angle(c) % 360,
        cat,
        size,
        style,
        `category-${c}`,
        cfg.width,
      ),
    );
  });
  return nodes;
}

/**
 * Min–max band: shade the per-spoke envelope of the peer series as an annulus of
 * per-sector quads; the last series ("us") is drawn on top by the caller.
 */
function peerBandNodes(
  cfg: ChartConfig,
  style: ChartStyle,
  web: RadarWeb,
  min: number,
  toRc: (v: number, c: number) => number,
  held: number,
): SceneNode[] {
  const { data } = cfg;
  const n = data.categories.length;
  const { cx, cy } = web;
  const angle = spokeAngle(n);
  const nodes: SceneNode[] = [];
  const peers = data.series.slice(0, -1);
  const minPts: ReturnType<typeof polar>[] = [];
  const maxPts: ReturnType<typeof polar>[] = [];
  for (let c = 0; c < n; c++) {
    const vals = peers.map((s) => s.values[c]).filter((v): v is number => v != null);
    // A spoke no peer has a value on is passed, as a series' own outline passes its blanks.
    if (!vals.length) continue;
    minPts.push(polar(cx, cy, toRc(Math.max(min, minOf(vals)), c), angle(c)));
    maxPts.push(polar(cx, cy, toRc(Math.max(min, maxOf(vals)), c), angle(c)));
  }
  if (minPts.length < 2) return nodes;
  // Between two spokes there is one stretch, not one there and one back.
  for (let c = 0; c < (minPts.length === 2 ? 1 : minPts.length); c++) {
    checkNodeBudget(held + nodes.length, nodes);
    const c2 = (c + 1) % minPts.length;
    nodes.push({
      kind: "polygon",
      points: [minPts[c], minPts[c2], maxPts[c2], maxPts[c]],
      fill: style.mutedText,
      fillOpacity: 0.16,
      name: `band-${c}`,
    });
  }
  nodes.push(
    { kind: "polygon", points: maxPts, stroke: style.mutedText, strokeWidth: 1, name: "band-max" },
    { kind: "polygon", points: minPts, stroke: style.mutedText, strokeWidth: 1, name: "band-min" },
  );
  return nodes;
}

/**
 * Stacked radar: draw each series as an annular band between the cumulative
 * level below it and its own cumulative level (part-to-whole across spokes).
 */
function stackedSeriesNodes(
  cfg: ChartConfig,
  style: ChartStyle,
  decor: Decorations,
  web: RadarWeb,
  toR: (v: number) => number,
): SceneNode[] {
  const { data } = cfg;
  const n = data.categories.length;
  const { cx, cy } = web;
  const angle = spokeAngle(n);
  const nodes: SceneNode[] = [];
  const cum = data.categories.map(() => 0);
  data.series.forEach((s, si) => {
    const innerPts = data.categories.map((_, c) => polar(cx, cy, toR(cum[c]), angle(c)));
    for (let c = 0; c < n; c++) cum[c] += Math.max(0, s.values[c] ?? 0);
    const outerPts = data.categories.map((_, c) => polar(cx, cy, toR(cum[c]), angle(c)));
    const color = seriesColor(style, si, s.color);
    nodes.push({
      kind: "polygon",
      points: [...outerPts, ...innerPts.slice().reverse()],
      fill: color,
      fillOpacity: decor.fillOpacity ?? 0.55,
      stroke: color,
      strokeWidth: 1.2,
      name: `series-${si}`,
    });
  });
  return nodes;
}

/** Series polygons: translucent fill (SVG), full-opacity outline + markers. */
function seriesPolygonNodes(
  cfg: ChartConfig,
  style: ChartStyle,
  decor: Decorations,
  web: RadarWeb,
  min: number,
  toRc: (v: number, c: number) => number,
  drawIdx: number[],
  held: number,
): SceneNode[] {
  const { data } = cfg;
  const { cx, cy } = web;
  const angle = spokeAngle(data.categories.length);
  const nodes: SceneNode[] = [];
  const defaultOpacity = data.series.length === 1 ? 0.25 : 0.18;
  drawIdx.forEach((si) => {
    const s = data.series[si];
    const color = seriesColor(style, si, s.color);
    // A blank is not a value: the outline goes straight from its neighbour to the next, not in to the centre as if it were the least.
    const measured = data.categories.map((_, c) => c).filter((c) => s.values[c] != null);
    const pts = measured.map((c) => polar(cx, cy, toRc(s.values[c]!, c), angle(c)));
    if (pts.length > 1)
      nodes.push({
        kind: "polygon",
        points: pts,
        fill: color,
        fillOpacity: decor.fillOpacity ?? defaultOpacity,
        stroke: color,
        strokeWidth: 1.6,
        name: `series-${si}`,
      });
    pts.forEach((p, i) => {
      const c = measured[i];
      checkNodeBudget(held + nodes.length, nodes);
      nodes.push({
        kind: "ellipse",
        cx: p.x,
        cy: p.y,
        rx: 2.4,
        ry: 2.4,
        fill: color,
        stroke: style.background,
        strokeWidth: 1,
        name: `marker-${si}-${c}`,
      });
    });
  });
  return nodes;
}

/** A ring's number stands right of the 12 o'clock spoke. Where an outline runs through it there and not on the left, it stands on the left. */
function clearRingNumbers(nodes: SceneNode[], cx: number): void {
  const outlines = nodes.flatMap((n) =>
    n.kind === "polygon" && /^(series-|band-m)/.test(n.name ?? "") ? [n.points] : [],
  );
  const struck = (b: Box) =>
    outlines.some((pts) =>
      pts.some((p, i) => {
        const q = pts[(i + 1) % pts.length];
        return segmentHitsBox(p.x, p.y, q.x, q.y, b);
      }),
    );
  for (const n of nodes) {
    if (n.kind !== "text" || !/^tick-/.test(n.name ?? "")) continue;
    const box = tightBox(n);
    // The digits, without the air over and under them.
    const ink = { ...box, y: box.y + box.h * 0.2, w: box.w * 0.9, h: box.h * 0.6 };
    if (!struck(ink) || struck({ ...ink, x: 2 * cx - ink.x - ink.w })) continue;
    n.x = 2 * cx - n.x - n.w;
    n.align = "right";
  }
}

/**
 * Legend entries: one per series, except in band mode, where the peers collapse
 * into one "Peer range" swatch plus the "us" series. Needed before the web is
 * fitted because the wrap walk decides how many rows to reserve.
 */
function radarLegendEntries(style: ChartStyle, series: Series[], band: boolean): LegendEntry[] {
  if (!band)
    return series.map((s, si) => ({ label: s.name, color: seriesColor(style, si, s.color), name: `legend-${si}` }));
  const us = series[series.length - 1];
  return [
    { label: "Peer range", color: style.mutedText, name: "legend-band" },
    { label: us.name, color: seriesColor(style, series.length - 1, us.color), name: "legend-us" },
  ];
}

/**
 * Radar (spider) chart: categories = spokes (first at 12 o'clock,
 * clockwise), series = polygons with translucent fills. Gridlines are
 * straight polygons by default (business style); scale is shared across
 * all spokes and ticked on the 12 o'clock spoke only.
 */
export function layoutRadar(cfg: ChartConfig, style: ChartStyle, decor: Decorations): LayoutResult {
  if (cfg.radar?.bars) return layoutRadialBars(cfg, style, decor);
  const { data } = cfg;
  const n = data.categories.length;
  // Stacked radar: series stack cumulatively along each spoke, so the scale
  // must reach the per-spoke sums, not the largest single value.
  const stacked = !!cfg.radar?.stacked && data.series.length >= 2;
  // Min–max band: shade the per-spoke envelope of the peer series (all but the
  // last) and draw the last series ("us") on top — the "peer range + us" view.
  const band = !!decor.radarBand && !stacked && data.series.length >= 2;
  const web = radarWeb(cfg, style, decor, radarLegendEntries(style, data.series, band));
  const { cx, cy, r } = web;
  const scale = radarScale(cfg, r, stacked);
  const { min, max, toR } = scale;

  // Per-spoke scales: normalise each spoke to its own maximum so spokes in
  // different KPI units become comparable in shape (numeric ticks dropped).
  const perSpoke = !!cfg.radar?.perSpoke && !stacked && data.series.length >= 1;
  // Each spoke's OWN scale (a 0–1 rate beside a count): 0 to its maximum, or from its lowest value where that is
  // below 0, as the shared scale is. Held at 0, -20 and -5 stood on one point with 0.
  const spokeScale = data.categories.map((_, c) => {
    if (!perSpoke) return { lo: min, hi: max };
    const at = data.series.map((s) => s.values[c] ?? 0);
    const lo = minOf(at, 0);
    return { lo, hi: Math.max(0, maxOf(at)) || (lo < 0 ? 0 : 1) };
  });
  const toRc = (v: number, c: number) => {
    if (!perSpoke) return toR(Math.max(min, v));
    const { lo, hi } = spokeScale[c];
    return ((Math.max(lo, v) - lo) / (hi - lo)) * r;
  };

  const nodes: SceneNode[] = [];
  const titleN = titleNode(cfg, style);
  if (titleN) nodes.push(titleN);
  // Pushed one by one: a spread of a cells-sized array overflows the call stack on a large grid.
  for (const n of ringNodes(cfg, style, decor, web, scale, perSpoke)) nodes.push(n);
  for (const n of spokeNodes(cfg, style, web, decor.categoryAxis, nodes.length)) nodes.push(n);
  if (band) for (const n of peerBandNodes(cfg, style, web, min, toRc, nodes.length)) nodes.push(n);
  if (stacked) {
    for (const n of stackedSeriesNodes(cfg, style, decor, web, toR)) nodes.push(n);
  } else {
    // In band mode only the last series ("us") is drawn over the band.
    const drawIdx = band ? [data.series.length - 1] : data.series.map((_, i) => i);
    for (const n of seriesPolygonNodes(cfg, style, decor, web, min, toRc, drawIdx, nodes.length)) nodes.push(n);
  }
  clearRingNumbers(nodes, cx);
  pushAll(nodes, radarLegendNodes(cfg, style, web));

  const angle = spokeAngle(n);
  return {
    nodes,
    anchors: {
      categoryX: data.categories.map((_, c) => polar(cx, cy, r, angle(c)).x),
      categoryWidth: data.categories.map(() => r / 2),
      columnTop: data.categories.map((_, c) => polar(cx, cy, r, angle(c)).y),
      columnValue: data.categories.map((_, c) => data.series[0]?.values[c] ?? 0),
      baselineY: cy,
      plot: { x: cx - r, y: cy - r, w: r * 2, h: r * 2 },
    },
  };
}

/** Concentric value rings of the radial bars, with their tick labels on the 12 o'clock line. */
function radialRingNodes(
  style: ChartStyle,
  web: RadarWeb,
  ticks: number[],
  toR: (v: number) => number,
  fmt: NumberFormat,
  onBar: (x: number, y: number) => boolean,
): { rings: SceneNode[]; labels: SceneNode[] } {
  const fs = style.fontSize;
  const { cx, cy, r } = web;
  const nodes: SceneNode[] = [];
  const labels: SceneNode[] = [];
  // The tick labels are fitted to the gap between the rings exactly as the radar web's are (see
  // ringNodes): shrunk to gap / 1.2 and dropped below 5pt, so a large font or a
  // small frame cannot stack them on top of each other.
  const ringTicks = ticks.filter((t) => t > 0);
  const radii = ringTicks.map(toR);
  const ringGap = radii.length > 1 ? minOf(radii.slice(1).map((x, i) => x - radii[i])) : r;
  const tickFs = Math.min(fs * 0.85, Math.max(0, ringGap) / 1.2);
  const tickScale = tickFs / (fs * 0.85);
  for (const t of ringTicks) {
    nodes.push({
      kind: "ellipse",
      cx,
      cy,
      rx: toR(t),
      ry: toR(t),
      fill: "none",
      stroke: style.gridline,
      strokeWidth: 0.75,
      name: `grid-${t}`,
    });
    if (tickFs < 5) continue;
    const text = formatNumber(t, fmt);
    const ink = textWidth(text, tickFs) + 2;
    const h = fs * 1.2 * tickScale;
    const y = cy - toR(t) - h / 2;
    // Beside the 12 o'clock line, on the side no bar covers; where both do, on a plate over the bars, which hid half of it.
    const covered = (x0: number) =>
      [0, 0.25, 0.5, 0.75, 1].some((u) => [0.1, 0.5, 0.9].some((v) => onBar(x0 + ink * u, y + h * v)));
    const right = !covered(cx + 3) || covered(cx - 3 - ink);
    if (right && covered(cx + 3))
      labels.push({ kind: "rect", x: cx + 2, y, w: ink, h, fill: style.background, name: `tick-plate-${t}` });
    labels.push({
      kind: "text",
      x: right ? cx + 3 : cx - 3 - fs * 3.4,
      y,
      w: fs * 3.4,
      h,
      text,
      fontSize: tickFs,
      color: style.mutedText,
      align: right ? "left" : "right",
      valign: "middle",
      name: `tick-${t}`,
    });
  }
  return { rings: nodes, labels };
}

/**
 * Radial (polar) bar chart / coxcomb: each category is an equal-angle sector
 * whose bar radius encodes its value, drawn from a small inner hole so it reads
 * as bars bent around a circle rather than a pie. A single series colours bars
 * by category (Nightingale rose); multiple series stack outward within each
 * sector. Concentric value rings give the scale.
 */
function layoutRadialBars(cfg: ChartConfig, style: ChartStyle, decor: Decorations): LayoutResult {
  const { data } = cfg;
  const n = data.categories.length;
  const fs = style.fontSize;
  const multi = data.series.length > 1;

  const web = radarWeb(
    cfg,
    style,
    decor,
    data.series.map((s, si) => ({
      label: s.name,
      color: seriesColor(style, si, s.color),
      name: `legend-${si}`,
    })),
  );
  const { cx, cy, r } = web;
  const innerR = r * 0.18;

  // Scale reaches the per-category stack sums (a single series is its own sum).
  const catSum = data.categories.map((_, c) => columnPositiveTotal(data.series, c));
  // No floor of 1 — see the radar web above: it only clamped data below 1.
  const rawTicks = niceTicks(0, cfg.scale?.max ?? Math.max(0, maxOf(catSum)), 4, tickStepFloor(cfg.numberFormat));
  const max = cfg.scale?.max ?? rawTicks[rawTicks.length - 1];
  // Same clamp as the radar web above: a pinned scale.max must not leave rings
  // outside the outer radius.
  const ticks = rawTicks.filter((t) => t <= max + 1e-9);
  if (!ticks.length) ticks.push(max);
  const fmt = resolveAxisFormat(ticks, cfg.numberFormat);
  // Same one-sided clamp, same fix — see the radar web above.
  const toR = (v: number) => innerR + (Math.min(max, Math.max(0, v)) / (max || 1)) * (r - innerR);
  const sector = 360 / Math.max(1, n);
  const angle = (c: number) => sector * c;
  const pad = sector * 0.12;

  const nodes: SceneNode[] = [];
  const titleN = titleNode(cfg, style);
  if (titleN) nodes.push(titleN);

  const onBar = (x: number, y: number) => {
    const deg = ((Math.atan2(x - cx, cy - y) * 180) / Math.PI + 360) % 360;
    const c = Math.floor(deg / sector);
    const within = deg - angle(c) >= pad / 2 && deg - angle(c) <= sector - pad / 2;
    return within && (catSum[c] ?? 0) > 0 && Math.hypot(x - cx, y - cy) <= toR(catSum[c]);
  };
  const scale = radialRingNodes(style, web, ticks, toR, fmt, onBar);
  pushAll(nodes, scale.rings);

  // Perimeter names: shrunk then dropped by the same neighbour check the radar
  // web uses, at the angle each sector's name is actually drawn at.
  const sizes = perimeterSizes(cfg, style, web, (k) => (c) => (360 / Math.max(1, k)) * (c + 0.5));
  data.categories.forEach((cat, c) => {
    checkNodeBudget(nodes.length, nodes);
    const a0 = (((angle(c) + pad / 2) % 360) + 360) % 360;
    const aSpan = sector - pad;
    let base = 0;
    data.series.forEach((s, si) => {
      const v = Math.max(0, s.values[c] ?? 0);
      if (v <= 0) return;
      const rin = toR(base);
      const rout = toR(base + v);
      base += v;
      const color = multi ? seriesColor(style, si, s.color) : seriesColor(style, c, s.colors?.[c]);
      nodes.push({
        kind: "wedge",
        cx,
        cy,
        r: rout,
        innerR: rin,
        startAngle: a0,
        endAngle: a0 + aSpan,
        fill: color,
        stroke: style.background,
        strokeWidth: 1,
        name: multi ? `bar-${c}-${si}` : `bar-${c}`,
      });
    });
    // Perimeter category label.
    const size = sizes[c];
    if (!decor.categoryAxis || !web.ringFits || size == null) return;
    const mid = angle(c) + sector / 2;
    nodes.push(
      perimeterLabelNode(
        polar(cx, cy, r + fs * 0.6, mid),
        ((mid % 360) + 360) % 360,
        cat,
        size,
        style,
        `category-${c}`,
        cfg.width,
      ),
    );
  });

  // Over the bars: under them the first bar covered half of each number.
  pushAll(nodes, scale.labels);

  // Series legend (multi-series stacks) — shared wrapping row, same as above.
  pushAll(nodes, radarLegendNodes(cfg, style, web));

  return {
    nodes,
    anchors: {
      categoryX: data.categories.map((_, c) => polar(cx, cy, r, angle(c) + sector / 2).x),
      categoryWidth: data.categories.map(() => (r - innerR) / 2),
      columnTop: data.categories.map((_, c) => polar(cx, cy, r, angle(c) + sector / 2).y),
      columnValue: catSum,
      baselineY: cy,
      plot: { x: cx - r, y: cy - r, w: r * 2, h: r * 2 },
    },
  };
}
