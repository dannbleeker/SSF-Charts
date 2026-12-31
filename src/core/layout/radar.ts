import { plateFill } from "../color";
import type { ChartConfig, ChartStyle, Decorations, NumberFormat, Series } from "../types";
import {
  ellipsize,
  extraLinesHeight,
  lineCount,
  maxLineCount,
  polar,
  textWidth,
  type SceneNode,
  type TextNode,
} from "../scene";
import { formatNumber, niceTicks, resolveAxisFormat, tickStepFloor } from "../format";
import { seriesColor } from "../style";
import { bandFontSize, fitPlot, footnoteH, legendRowCount, livableScale, titleHeight, titleNode } from "./frame";
import { legendRow, type LayoutResult, type LegendEntry } from "./column";
import { columnPositiveTotal } from "./totals";
import { maxOf, minOf, pushAll } from "../agg";
import { insidePolygon } from "../band-labels";
import { checkNodeBudget } from "../node-budget";
import { segmentHitsBox, tightBox, type Box } from "../collide";

/** Smallest a perimeter name may be drawn before it is dropped: below 5pt it is present without being readable. */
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
  // Zero when the band would not be ON the canvas: `legendH` both reserves the strip and gates the draw, so one number
  // keeps the two in step. Chrome that cannot be paid for is not drawn.
  const legendH = titleH + legendRows * fs * 1.6 <= cfg.height ? legendRows * fs * 1.6 : 0;
  // Fitted so the centre and radius derive from a positive box, even on a frame too short for title, legend and footnote.
  const box = fitPlot(cfg, { x: 0, y: titleH + legendH, w: cfg.width, h: cfg.height - titleH - legendH - footH });
  const cx = box.x + box.w / 2;
  const cy = box.y + box.h / 2;
  // Perimeter labels need a margin around the web. Bounded, so one long name does not shrink the web to a dot: it is
  // cut to the same bound where it is drawn.
  const labelW = Math.max(
    0,
    maxOf(data.categories.map((c) => Math.min(textWidth(c, fs), cfg.width * PERIM_NAME_SHARE))),
  );
  // `fs * 2` is the vertical room for the perimeter ring: it sits `fs * 0.6` off the web and the label above it (or,
  // at 180 degrees, below it) is `1.4 * fs` tall.
  const more = extraLinesHeight(maxLineCount(data.categories), fs);
  const rWant = Math.min(box.w / 2 - labelW - fs, box.h / 2 - fs * 2 - more);
  // A web smaller than a dot (`rWant < 1`) has no room for the perimeter ring: the ring is dropped (`ringFits`)
  // rather than drawn off the chart.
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
  // Lines past the first grow away from the web: up over the top spoke, down under the bottom one, both ways beside it.
  const more = extraLinesHeight(lineCount(text), size);
  const top = a < 10 || a > 350;
  const bottom = Math.abs(a - 180) < 10;
  return {
    x: align === "center" ? p.x - w / 2 : align === "left" ? p.x : p.x - w,
    y: p.y - (top ? size * 1.4 + more : bottom ? 0 : size * 0.7 + more / 2),
    w,
    h: size * 1.4 + more,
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
 * The room a name has along the ring is the chord between two adjacent spokes; a single spoke has no neighbour
 * (`sin(PI / 1)` is zero), so it gets the chart font. The chord says nothing of names side by side near the top and
 * bottom, where their WIDTH limits them, so each name is also shrunk until it no longer overlaps its two adjacent
 * neighbours, measured at the same size.
 *
 * Shrink, then drop, and nothing moves: nudging a name apart puts it beside the wrong spoke, and a web is read by
 * which axis a point sits on. Only the adjacent spokes are checked, because yielding to the neighbour already
 * clears the names beyond it.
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
   * Where a perimeter label lands, at a given size: the one box both the crowding check and the drawn node use. The
   * anchor does not move with `size`, so shrinking pulls a label in around its anchor and it cannot travel to
   * another spoke.
   */
  const boxAt = (c: number, size: number) =>
    perimeterBox(polar(cx, cy, r + fs * 0.6, angle(c)), angle(c) % 360, data.categories[c] ?? "", size, cfg.width);
  // Overlapping AREA (more than 1 sq pt), not extent on both axes: a thin sliver is still two names touching, and
  // area is how the frame gate measures overlap.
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
  // `all` is cells-scaled (series x categories) so it must be FOLDED, not spread: a large grid overflows the
  // argument list. `spokeSum` is category-scaled and safe.
  //
  // The auto domain is the data's own, anchored at 0 and not floored at 1, so a radar of fractions gets fraction
  // rings, and a negative value gets a lower bound instead of piling onto the centre. A stacked web only stacks the
  // positive parts (`columnPositiveTotal`), so its floor stays 0.
  const tickMax = stacked ? Math.max(0, maxOf(spokeSum)) : maxOf(all, 0);
  const tickMin = stacked ? 0 : minOf(all, 0);
  const minStep = tickStepFloor(cfg.numberFormat);
  const pin = livableScale(cfg.scale, niceTicks(tickMin, tickMax, 4, minStep));
  const rawTicks = niceTicks(Math.min(0, pin.min ?? tickMin), pin.max ?? tickMax, 4, minStep);
  const min = pin.min ?? rawTicks[0];
  const max = pin.max ?? rawTicks[rawTicks.length - 1];
  // Clamp to the RESOLVED domain, as valueScale does: niceTicks rounds outward from the auto range while min/max may
  // come from cfg.scale, so a pinned scale would leave rings past the outer radius.
  const ticks = rawTicks.filter((t) => t >= min - 1e-9 && t <= max + 1e-9);
  if (!ticks.length) ticks.push(max);
  const fmt = resolveAxisFormat(ticks, cfg.numberFormat);
  // Clamped at BOTH ends: a value outside a pinned `scale` must not leave the web.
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
   * A ring's tick label is centred on its ring in a box `fs * 1.2` tall, so its font is bound by the gap between
   * rings (measured from the rings themselves: the outermost radius is not one of the drawn rings) and dropped below
   * 5pt.
   */
  const ringGap = rings.length > 1 ? minOf(rings.slice(1).map((x, i) => x.rr - rings[i].rr)) : r;
  const tickGap = Math.max(0, ringGap);
  const tickFs = Math.min(fs * 0.85, tickGap / 1.2);
  // The box is `fs * 1.2` for a font of `fs * 0.85`, deliberately taller than the text, so the two shrink TOGETHER:
  // the ratio is exactly 1 whenever the tick font is untouched.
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
      const text = formatNumber(t, fmt);
      nodes.push({
        kind: "text",
        x: cx + 3,
        y: cy - rr - fs * 0.6 * tickScale,
        w: ringNumberWidth(text, tickFs, fs),
        h: fs * 1.2 * tickScale,
        text,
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
 * One spoke per category, each followed by its perimeter name, which is dropped when the ring will not fit or when
 * the chord between two spokes cannot carry a legible label.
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
    minPts.push(polar(cx, cy, toRc(minOf(vals), c), angle(c)));
    maxPts.push(polar(cx, cy, toRc(maxOf(vals), c), angle(c)));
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
    const paint = { fill: color, fillOpacity: decor.fillOpacity ?? 0.55 };
    const outline = { stroke: color, strokeWidth: 1.2, name: `series-${si}` };
    // The innermost band has the centre inside it and no inner edge.
    if (si === 0) {
      nodes.push({ kind: "polygon", points: outerPts, ...paint, ...outline });
      return;
    }
    nodes.push(
      {
        kind: "polygon",
        // Each loop ends where it began, so the sector between the last spoke and the first is in the band too. The step from one
        // loop to the other is no edge of the band: it is filled across and not stroked.
        points: [...outerPts, outerPts[0], innerPts[0], ...innerPts.slice().reverse()],
        ...paint,
        name: `series-fill-${si}`,
      },
      { kind: "polygon", points: outerPts, ...outline },
    );
  });
  return nodes;
}

/** Series polygons: translucent fill (SVG), full-opacity outline + markers. */
function seriesPolygonNodes(
  cfg: ChartConfig,
  style: ChartStyle,
  decor: Decorations,
  web: RadarWeb,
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

/**
 * The box of a ring's number. The geometry that keeps one off names and outlines takes the narrower of the box and the
 * writing, so a box narrower than a long number ("5,000 million DKK") hid its tail from all of it.
 */
const ringNumberWidth = (text: string, size: number, fs: number): number =>
  Math.max(fs * 3.4, textWidth(text, size) + 2);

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
 * A ring's number stands under a spoke's name that reaches into it. It is left out where that would take it more than half
 * a ring from its own ring, or onto the next ring's number. `plateAt` answers the plate a number needs where it lands.
 */
function ringNumbersOffTheNames(nodes: SceneNode[], plateAt?: (n: TextNode) => SceneNode | undefined): SceneNode[] {
  const texts = nodes.filter((n): n is TextNode => n.kind === "text" && !!n.text);
  const names = texts.filter((n) => /^category-/.test(n.name ?? "")).map(tightBox);
  const numbers = texts.filter((n) => /^tick-/.test(n.name ?? ""));
  const overlap = (a: Box, b: Box) => a.x < b.x + b.w && a.x + a.w > b.x && a.y < b.y + b.h && a.y + a.h > b.y;
  // Where each ring crosses the 12 o'clock spoke: a circle's top, or a web's first corner.
  const tops = nodes
    .flatMap((n) => {
      // A ring below zero is named `grid--40`, so no digit is asked for.
      if (!/^grid-/.test(n.name ?? "")) return [];
      return n.kind === "ellipse" ? [n.cy - n.ry] : n.kind === "polygon" && n.points.length ? [n.points[0].y] : [];
    })
    .sort((a, b) => a - b);
  // A single ring's number has no other ring to be read by.
  const gap = tops.length > 1 ? minOf(tops.slice(1).map((y, i) => y - tops[i])) : Infinity;
  const out = new Set<SceneNode>();
  const added = new Map<SceneNode, SceneNode>();
  for (const n of numbers) {
    // A radial bar's number stands on a plate, which goes where it goes.
    const plate = nodes.find((p) => p.name === n.name!.replace("tick-", "tick-plate-"));
    let dy = 0;
    // Down past every name it meets, the next spoke's too, until it is clear or too far from its ring.
    for (let over = names.filter((b) => overlap(b, tightBox(n))); over.length && dy <= gap / 2;) {
      const step = maxOf(over.map((b) => b.y + b.h - tightBox(n).y));
      n.y += step;
      dy += step;
      over = names.filter((b) => overlap(b, tightBox(n)));
    }
    if (!dy) continue;
    if (plate?.kind === "rect") plate.y += dy;
    const box = tightBox(n);
    const under = plate ? undefined : plateAt?.(n);
    if (under) added.set(n, under);
    if (dy > gap / 2 || numbers.some((o) => o !== n && overlap(box, tightBox(o)))) {
      out.add(n);
      if (plate) out.add(plate);
    }
  }
  if (!out.size && !added.size) return nodes;
  return nodes.flatMap((n) => (out.has(n) ? [] : added.has(n) ? [added.get(n)!, n] : [n]));
}

/** The rings' numbers go over the series, which would tint or hide them, and on a plate where a strong fill is under them (as the radial bars' do). */
function ringNumbersOverTheFills(nodes: SceneNode[], style: ChartStyle): void {
  const numbers: TextNode[] = [];
  const rest = nodes.filter((n) => {
    if (n.kind !== "text" || !/^tick-/.test(n.name ?? "")) return true;
    numbers.push(n);
    return false;
  });
  const strong = rest.flatMap((n) => (n.kind === "polygon" && n.fill && (n.fillOpacity ?? 1) >= 0.5 ? [n.points] : []));
  nodes.length = 0;
  pushAll(nodes, rest);
  for (const n of numbers) {
    const w = textWidth(n.text, n.fontSize) + 2;
    const x = n.align === "right" ? n.x + n.w - w + 1 : n.x - 1;
    if (strong.some((pts) => insidePolygon(pts, x + w / 2, n.y + n.h / 2)))
      nodes.push({
        kind: "rect",
        x,
        y: n.y,
        w,
        h: n.h,
        fill: plateFill(style.background),
        name: n.name!.replace("tick-", "tick-plate-"),
      });
    nodes.push(n);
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
  const perSpoke = !!cfg.radar?.perSpoke && !cfg.radar.stacked && data.series.length >= 1;
  // Each spoke's OWN scale (a 0-1 rate beside a count): 0 to its maximum, or from its lowest value where that is
  // below 0, as the shared scale is.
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

  let nodes: SceneNode[] = [];
  const titleN = titleNode(cfg, style);
  if (titleN) nodes.push(titleN);
  // Pushed one by one: a spread of a cells-sized array overflows the call stack on a large grid.
  for (const n of ringNodes(cfg, style, decor, web, scale, perSpoke)) nodes.push(n);
  for (const n of spokeNodes(cfg, style, web, decor.categoryAxis, nodes.length)) nodes.push(n);
  if (band) for (const n of peerBandNodes(cfg, style, web, toRc, nodes.length)) nodes.push(n);
  if (stacked) {
    for (const n of stackedSeriesNodes(cfg, style, decor, web, toR)) nodes.push(n);
  } else {
    // In band mode only the last series ("us") is drawn over the band.
    const drawIdx = band ? [data.series.length - 1] : data.series.map((_, i) => i);
    for (const n of seriesPolygonNodes(cfg, style, decor, web, toRc, drawIdx, nodes.length)) nodes.push(n);
  }
  clearRingNumbers(nodes, cx);
  nodes = ringNumbersOffTheNames(nodes);
  ringNumbersOverTheFills(nodes, style);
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
  // The tick labels are fitted to the gap between the rings as in `ringNodes`: shrunk to gap / 1.2 and dropped below 5pt.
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
      labels.push({
        kind: "rect",
        x: cx + 2,
        y,
        w: ink,
        h,
        fill: plateFill(style.background),
        name: `tick-plate-${t}`,
      });
    const w = ringNumberWidth(text, tickFs, fs);
    labels.push({
      kind: "text",
      x: right ? cx + 3 : cx - 3 - w,
      y,
      w,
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

/** The plate under a radial ring's number that has been moved onto a bar, or nothing where no bar is under it. */
function plateOnBar(n: TextNode, style: ChartStyle, onBar: (x: number, y: number) => boolean): SceneNode | undefined {
  const w = textWidth(n.text, n.fontSize) + 2;
  const x = n.align === "right" ? n.x + n.w - w + 1 : n.x - 1;
  const under = [0, 0.25, 0.5, 0.75, 1].some((u) => [0.1, 0.5, 0.9].some((v) => onBar(x + w * u, n.y + n.h * v)));
  if (!under) return undefined;
  const name = n.name!.replace("tick-", "tick-plate-");
  return { kind: "rect", x, y: n.y, w, h: n.h, fill: plateFill(style.background), name };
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
  // The bars start at zero, so of a pinned scale only the maximum counts, and only one over zero.
  const pinned = (cfg.scale?.max ?? 0) > 0 ? cfg.scale?.max : undefined;
  const rawTicks = niceTicks(0, pinned ?? Math.max(0, maxOf(catSum)), 4, tickStepFloor(cfg.numberFormat));
  const max = pinned ?? rawTicks[rawTicks.length - 1];
  // Clamp to the resolved domain: a pinned scale.max must not leave rings outside the outer radius.
  const ticks = rawTicks.filter((t) => t <= max + 1e-9);
  if (!ticks.length) ticks.push(max);
  const fmt = resolveAxisFormat(ticks, cfg.numberFormat);
  // Clamped at both ends, as the radar web's `toR` is.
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

  // Over the bars, so the first bar does not cover half of each number.
  pushAll(nodes, scale.labels);

  // Series legend (multi-series stacks) — shared wrapping row, same as above.
  pushAll(nodes, radarLegendNodes(cfg, style, web));

  return {
    nodes: ringNumbersOffTheNames(nodes, (n) => plateOnBar(n, style, onBar)),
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
