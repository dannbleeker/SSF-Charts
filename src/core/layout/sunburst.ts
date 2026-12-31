import type { ChartConfig, ChartStyle, Decorations, LayoutAnchors } from "../types";
import {
  contrastInk,
  ellipsizeName,
  extraLinesHeight,
  inkLines,
  lineCount,
  maxLineCount,
  nameBeside,
  polar,
  textWidth,
  type SceneNode,
  type TextNode,
} from "../scene";
import { clipToWidth } from "../elements";
import { formatNumber, resolveFormat } from "../format";
import { airAcrossMiddle } from "./pie-labels";
import { lerpColor, flatOver } from "../color";
import { bandFontSize, fitPlot, footnoteH, titleHeight, titleNode, MIN_LABEL_FS, READABLE_FS } from "./frame";
import { PALETTE, paletteColor } from "../style";
import type { LayoutResult } from "./column";

/** One drawn category: its full label, its (positive) value, and its row in the datasheet. */
interface Item {
  label: string;
  value: number;
  i: number;
}

/** The ring's centre and radii, and whether the frame has room for labels outside it. */
interface Ring {
  cx: number;
  cy: number;
  r: number;
  rInner: number;
  rMid: number;
  /** An outside label needs the margins reserved for it; without them the outer labels are dropped. */
  outerLabelsFit: boolean;
}

/** Every outside label, kept so each can be fitted to its neighbour after placement. */
interface OutsideLabel {
  node: TextNode;
  text: string;
  /** The value after the name: a label too long for its room loses letters of the name, never the number. */
  numbers: string;
  color: string;
  rightHalf: boolean;
  /** The ring point this label hangs off — its anchor, needed to re-place it. */
  px: number;
  cy: number;
  room: number;
}

/** Where a label goes and what it says; `placeLabel` works out how big it can be. */
interface LabelSpec {
  /** Radius of the point the label hangs off (or is centred on, inside). */
  rr: number;
  midAngle: number;
  text: string;
  numbers?: string;
  color: string;
  name: string;
  outside: boolean;
  /** The wedge's angular span, which is the room this label actually has. */
  spanDeg: number;
  /** For an inside label, the radial thickness of the ring it sits in. */
  band?: number;
}

/** What the wedge builders share: the settings, the ring, and where nodes and labels collect. */
interface RingCtx {
  cfg: ChartConfig;
  style: ChartStyle;
  decor: Decorations;
  ring: Ring;
  nodes: SceneNode[];
  outside: OutsideLabel[];
  /** The names of slices too thin for one beside them (`THIN_SLICE`), for `nameThinSlices`. */
  thin: LabelSpec[];
}

/** Under this many degrees a slice's own arc is no room for a name: it gets one only where the others leave a place. */
const THIN_SLICE = 12;

const norm = (a: number) => ((a % 360) + 360) % 360;
const groupOf = (label: string) => (label.includes("|") ? label.split("|")[0].trim() : "");
const labelOf = (label: string) => (label.includes("|") ? label.split("|").slice(1).join("|").trim() : label);

/** The fraction of the chart font every sunburst label starts from. */
const LABEL_SCALE = 0.85;

/** The most of the frame the outer names may take beside the ring: the ring gets the rest (but never under six font sizes). */
const OUTER_LABEL_SHARE = 0.3;

/**
 * The ring's centre and radii for this frame. Reserves what the OUTER labels actually occupy: they sit at radius
 * r + fs*0.7 in a box fs*1.4 tall and as wide as their text.
 */
function ringGeometry(
  cfg: ChartConfig,
  style: ChartStyle,
  decor: Decorations,
  /** The texts beside the ring, as they are written there. */
  outer: string[],
  grouped: boolean,
): Ring {
  const fs = style.fontSize;
  const titleH = titleHeight(cfg, style);
  const footH = footnoteH(cfg, style, decor);
  // Fitted so the centre and radius come off a positive box, even on a frame too short for title and footnote.
  const box = fitPlot(cfg, { x: 0, y: titleH, w: cfg.width, h: cfg.height - titleH - footH });
  const cx = box.x + box.w / 2;
  const cy = box.y + box.h / 2;
  const outerLabels = decor.segmentLabels ? outer : [];
  // Bounded, so one long name does not squeeze the ring to a dot: `placeLabel` cuts it to the room it has.
  const labelW = Math.min(
    Math.max(cfg.width * OUTER_LABEL_SHARE, fs * 6),
    outerLabels.reduce((m, t) => Math.max(m, textWidth(t, fs * LABEL_SCALE) + 4), 0),
  );
  // Only the label's own half-height clears the canvas edge; the rest of the box
  // is centred on the label anchor.
  const more = extraLinesHeight(maxLineCount(outerLabels), fs * LABEL_SCALE);
  const beside = Math.min(box.w / 2 - labelW - fs * 0.9, box.h / 2 - fs * 1.4 - more / 2);
  const alone = Math.min(box.w, box.h) / 2 - fs * 0.5;
  // Names that would leave no ring to speak of are not drawn, and take no room.
  const outerLabelsFit = outerLabels.length > 0 && beside >= Math.min(fs * 2, alone * 0.5);
  const rWant = outerLabelsFit ? beside : alone;
  // Floored at 1pt, and like the tilemap's tile and the radar's web it yields to the frame: a small ring is still a
  // ring, and a label drawn off the chart is not there at all.
  const r = Math.max(1, rWant);
  const rInner = r * 0.32;
  return {
    cx,
    cy,
    r,
    rInner,
    rMid: grouped ? r * 0.6 : rInner,
    // Inside labels are bounded by their wedge and unaffected.
    outerLabelsFit,
  };
}

/**
 * The width the ring leaves a label of font size `lf` centred on `p` (on the circle of radius `rr`, in a ring `band`
 * thick): the stretch of the ring on that side of the hole at the label's height, doubled for the nearer end.
 */
function ringRoom(ring: Ring, p: { x: number; y: number }, rr: number, band: number, lf: number): number {
  const rIn = rr - band / 2;
  const rOut = rr + band / 2;
  const dy = Math.abs(p.y - ring.cy);
  const half = (r: number, d: number) => (d < r ? Math.sqrt(r * r - d * d) : 0);
  // The label's near and far edges, so its corners clear the hole and stay inside the rim.
  const inner = half(rIn, Math.max(0, dy - lf * 0.55));
  const outer = half(rOut, dy + lf * 0.55);
  const dx = p.x - ring.cx;
  const near = inner > 0 ? (dx >= 0 ? dx - inner : -dx - inner) : outer - Math.abs(dx);
  const far = outer - Math.abs(dx);
  return 2 * Math.max(0, Math.min(near, far) - 2);
}

/**
 * Size and place one label, or answer null when it is not drawn. An OUTSIDE label is clipped to the room between the
 * ring and the frame and its size is bounded by the ARC its wedge gives it at its own radius. An INSIDE label is
 * bounded by the CHORD of the wedge at its radius, as the pie's inside labels are.
 */
function placeLabel(ctx: RingCtx, spec: LabelSpec): OutsideLabel | null {
  const { cfg, decor, ring } = ctx;
  const fs = ctx.style.fontSize;
  const { rr, midAngle, text, numbers = "", color, name, outside, spanDeg, band = Infinity } = spec;
  if (!decor.segmentLabels) return null;
  if (outside && !ring.outerLabelsFit) return null;
  const rightHalf = norm(midAngle) < 180;
  const p = polar(ring.cx, ring.cy, rr, midAngle);
  const arc = (2 * Math.PI * rr * Math.min(360, Math.max(0, spanDeg))) / 360;
  const chord = 2 * rr * Math.sin((Math.min(spanDeg, 180) * Math.PI) / 360);
  // An inside label is bounded sideways by its own wedge and vertically by the frame: the room it has is what lies
  // between its anchor and the nearer edge, doubled because the ink is centred on the anchor, and a band that cannot
  // carry a readable name loses it. The ratio is the label's own ink (0.57 of a font size below its anchor, 0.44
  // above), not its box. Not the ring's thickness alone: an inside label may stand a little proud of its band.
  let lf = outside
    ? Math.min(fs * LABEL_SCALE, arc / 1.4)
    : Math.min(
        bandFontSize(fs * LABEL_SCALE, 2 * Math.min(p.y, cfg.height - p.y), 1.15),
        // …and by the RING it sits in, which separates one inside label from the next.
        bandFontSize(fs * LABEL_SCALE, band, 1.05),
      );
  // An outside label fitted to a thin wedge may come out under the floor, where an
  // inside one is already 0 or at least the floor (`bandFontSize`): not drawn.
  if (!(lf >= MIN_LABEL_FS)) return null;
  // An inside label is centred on its anchor and must stay on its RING: wider than the ring is at that height it spills
  // white text onto the hole. The whole name is shrunk to the floor by the engine's own measure; only where even that
  // does not fit it is cut, at the largest size from READABLE_FS down that keeps three letters of it, else left out.
  let room = outside ? Math.max(lf, (rightHalf ? cfg.width - p.x : p.x) - 2) : Math.max(1, chord);
  if (!outside && Number.isFinite(band)) {
    let f = lf;
    for (; f >= MIN_LABEL_FS && textWidth(text, f) > ringRoom(ring, p, rr, band, f); f -= 0.5);
    if (f >= MIN_LABEL_FS) lf = f;
    else {
      const cut = (g: number) => clipToWidth(text, g, Math.max(1, Math.min(chord, ringRoom(ring, p, rr, band, g))));
      f = Math.min(READABLE_FS, lf);
      for (; f >= MIN_LABEL_FS && cut(f).replace("…", "").length < 3; f -= 0.5);
      if (f < MIN_LABEL_FS) return null;
      lf = f;
      room = Math.max(1, Math.min(chord, ringRoom(ring, p, rr, band, f)));
    }
  }
  const lfScale = lf / (fs * LABEL_SCALE);
  const shown = numbers ? ellipsizeName(text, numbers, lf, false, room, "value") : clipToWidth(text, lf, room);
  if (!outside && !shown) return null;
  const w = textWidth(shown, lf) + 4;
  const node: TextNode = {
    kind: "text",
    x: outside ? (rightHalf ? p.x : p.x - w) : p.x - w / 2,
    // As a RATIO of the unshrunk size, so the box and the font move together and nothing moves when nothing shrank.
    y: p.y - fs * 0.7 * lfScale - extraLinesHeight(lineCount(shown), lf) / 2,
    w,
    h: fs * 1.4 * lfScale + extraLinesHeight(lineCount(shown), lf),
    text: shown,
    fontSize: lf,
    color,
    align: outside ? (rightHalf ? "left" : "right") : "center",
    valign: "middle",
    name,
  };
  return { node, text, numbers, color, rightHalf, px: p.x, cy: p.y, room };
}

/**
 * Place a label and add it to the scene. `placeLabel` fits an outside label to its own wedge's ARC, which says nothing
 * of where the neighbour's midpoint falls, so the outside labels are kept and `fitOutsideLabels` fits each to the
 * vertical gap it actually has.
 */
function addLabel(ctx: RingCtx, spec: LabelSpec): void {
  if (spec.outside && spec.spanDeg < THIN_SLICE) {
    ctx.thin.push(spec);
    return;
  }
  const placed = placeLabel(ctx, spec);
  if (!placed) return;
  ctx.nodes.push(placed.node);
  if (spec.outside) ctx.outside.push(placed);
}

/** Items gathered under their group, in order of first appearance. */
function groupItems(items: Item[]): { name: string; total: number; members: Item[] }[] {
  const groups: { name: string; total: number; members: Item[] }[] = [];
  for (const it of items) {
    const g = groupOf(it.label);
    let e = groups.find((x) => x.name === g);
    if (!e) {
      e = { name: g, total: 0, members: [] };
      groups.push(e);
    }
    e.total += it.value;
    e.members.push(it);
  }
  return groups;
}

/** Two rings: the groups inside, each group's items outside it. */
function groupedWedges(ctx: RingCtx, items: Item[], total: number, palette: string[]): void {
  const { style, ring, nodes } = ctx;
  const { cx, cy, r, rInner, rMid } = ring;
  const fs = style.fontSize;
  let angle = 0;
  groupItems(items).forEach((g, gi) => {
    const span = (g.total / total) * 360;
    const gColor = paletteColor(palette, gi);
    const a0 = norm(angle);
    nodes.push({
      kind: "wedge",
      cx,
      cy,
      r: rMid,
      innerR: rInner,
      startAngle: a0,
      endAngle: a0 + span,
      fill: gColor,
      stroke: style.background,
      strokeWidth: 1,
      name: `group-${gi}`,
    });
    if (span >= 16)
      addLabel(ctx, {
        rr: (rInner + rMid) / 2,
        midAngle: angle + span / 2,
        text: g.name,
        color: contrastInk(gColor, style.background),
        name: `group-label-${gi}`,
        outside: false,
        spanDeg: span,
        band: rMid - rInner,
      });
    let a2 = angle;
    g.members.forEach((m, mi) => {
      const mspan = (m.value / g.total) * span;
      const mColor = lerpColor(flatOver(gColor, style.background), style.background, 0.16 + 0.12 * (mi % 4));
      const ma0 = norm(a2);
      nodes.push({
        kind: "wedge",
        cx,
        cy,
        r,
        innerR: rMid,
        startAngle: ma0,
        endAngle: ma0 + mspan,
        fill: mColor,
        stroke: style.background,
        strokeWidth: 1,
        name: `slice-${m.i}`,
      });
      addLabel(ctx, {
        rr: r + fs * 0.7,
        midAngle: a2 + mspan / 2,
        text: labelOf(m.label),
        color: style.text,
        name: `label-${m.i}`,
        outside: true,
        spanDeg: mspan,
      });
      a2 += mspan;
    });
    angle += span;
  });
}

/** One ring: a doughnut of the items, each labelled with its value. */
function singleRingWedges(
  ctx: RingCtx,
  items: Item[],
  total: number,
  fillOf: (i: number) => string,
  fmt: ReturnType<typeof resolveFormat>,
): void {
  const { style, ring, nodes } = ctx;
  const fs = style.fontSize;
  let angle = 0;
  items.forEach((m) => {
    const span = (m.value / total) * 360;
    const a0 = norm(angle);
    nodes.push({
      kind: "wedge",
      cx: ring.cx,
      cy: ring.cy,
      r: ring.r,
      innerR: ring.rInner,
      startAngle: a0,
      endAngle: a0 + span,
      fill: fillOf(m.i),
      stroke: style.background,
      strokeWidth: 1,
      name: `slice-${m.i}`,
    });
    addLabel(ctx, {
      rr: ring.r + fs * 0.7,
      midAngle: angle + span / 2,
      text: m.label,
      numbers: formatNumber(m.value, fmt),
      color: style.text,
      name: `label-${m.i}`,
      outside: true,
      spanDeg: span,
    });
    angle += span;
  });
}

/** A text node's ink height as a multiple of its font size. */
const INK_RATIO = 1.01;
/** How snugly a label shrunk to a gap fills it: just inside. */
const SNUG = 0.95;

/** The half of each neighbour's ink the gap between them has to carry. */
function halfInks(a: OutsideLabel, b: OutsideLabel): number {
  return (a.node.fontSize * inkLines(a.node.text) + b.node.fontSize * inkLines(b.node.text)) / 2;
}

/**
 * The one of two neighbours that goes: past the floor shrinking cannot separate them, so ONE goes, the smaller font (the narrower
 * wedge, the smaller share). Dropping both loses a label the survivor's room could have carried.
 */
function smallerOfTwoTooClose(prev: OutsideLabel, cur: OutsideLabel): OutsideLabel | undefined {
  const gap = cur.cy - prev.cy;
  const fit = (gap / INK_RATIO / ((inkLines(prev.node.text) + inkLines(cur.node.text)) / 2)) * SNUG;
  if (halfInks(prev, cur) * INK_RATIO <= gap || fit >= MIN_LABEL_FS) return undefined;
  return prev.node.fontSize <= cur.node.fontSize ? prev : cur;
}

/**
 * Fit every outside label to the vertical gap it actually has, shrinking the nodes in place; returns the ones that had
 * to go. Each is already bounded by its own wedge's arc, which is blind to the neighbour (a wide wedge beside a narrow
 * one earns a tall label and still sits close to it). The gap between two neighbours carries HALF of each label's ink,
 * so sizing both to `gap / INK_RATIO` makes the half-heights sum to the gap, and `SNUG` takes it just inside. Below the
 * floor the label is dropped. Sides are independent: pooling them would shrink labels with no neighbour near them.
 */
function fitOutsideLabels(outside: OutsideLabel[], fs: number): Set<TextNode> {
  const dropped = new Set<TextNode>();
  for (const side of [true, false]) {
    const mine = outside.filter((l) => l.rightHalf === side).sort((a, b) => a.cy - b.cy);
    const kept: OutsideLabel[] = [];
    for (const cur of mine) {
      // A label that goes leaves the one before it as the neighbour.
      while (kept.length && smallerOfTwoTooClose(kept[kept.length - 1], cur) === kept[kept.length - 1])
        dropped.add(kept.pop()!.node);
      const prev = kept[kept.length - 1];
      if (prev && smallerOfTwoTooClose(prev, cur)) {
        dropped.add(cur.node);
        continue;
      }
      kept.push(cur);
      if (!prev) continue;
      const gap = cur.cy - prev.cy;
      if (halfInks(prev, cur) * INK_RATIO <= gap) continue;
      const fit = (gap / INK_RATIO / ((inkLines(prev.node.text) + inkLines(cur.node.text)) / 2)) * SNUG;
      for (const l of [prev, cur]) {
        if (l.node.fontSize <= fit) continue;
        // Re-clip at the new size: a smaller font fits more characters into the same room.
        const scale = fit / (fs * LABEL_SCALE);
        l.node.fontSize = fit;
        l.node.text = l.numbers
          ? ellipsizeName(l.text, l.numbers, fit, false, l.room, "value")
          : clipToWidth(l.text, fit, l.room);
        l.node.w = textWidth(l.node.text, fit) + 4;
        // Re-anchored from the ring point, not nudged from the old box: a
        // right-aligned label's x is `px - w`, so a narrower box moves it.
        l.node.x = l.rightHalf ? l.px : l.px - l.node.w;
        const more = extraLinesHeight(lineCount(l.node.text), fit);
        l.node.y = l.cy - fs * 0.7 * scale - more / 2;
        l.node.h = fs * 1.4 * scale + more;
      }
    }
  }
  return dropped;
}

/**
 * The names of the thin slices, the largest first, each only where it stands clear of every name on its side of the ring:
 * a slice's own arc cannot hold one, but beside a wide neighbour there is often room.
 */
function nameThinSlices(ctx: RingCtx, standing: OutsideLabel[]): void {
  for (const spec of [...ctx.thin].sort((a, b) => b.spanDeg - a.spanDeg)) {
    // Judged by the room around it, not by its arc.
    const placed = placeLabel(ctx, { ...spec, spanDeg: 360 });
    if (!placed) continue;
    const meets = (o: OutsideLabel) =>
      o.rightHalf === placed.rightHalf && Math.abs(o.cy - placed.cy) < halfInks(o, placed) * INK_RATIO;
    if (standing.some(meets)) continue;
    standing.push(placed);
    ctx.nodes.push(placed.node);
  }
}

/**
 * Sunburst: a two-ring hierarchical pie. Categories named "Group | Item" put
 * the groups on the inner ring (angular span ∝ group total) and their items on
 * the outer ring (sub-spans within the parent). Without "|" it degrades to a
 * single-ring doughnut. Wedges render everywhere (rectangle fans for the rings in the add-in).
 */
export function layoutSunburst(cfg: ChartConfig, style: ChartStyle, decor: Decorations): LayoutResult {
  const { data } = cfg;
  const palette = cfg.style?.palette ?? PALETTE;
  const items = data.categories
    .map((c, i) => ({ label: c, value: Math.max(0, data.series[0]?.values[i] ?? 0), i }))
    .filter((r) => r.value > 0);
  const total = items.reduce((a, r) => a + r.value, 0) || 1;
  const fmt = resolveFormat(
    items.map((r) => r.value),
    cfg.numberFormat,
  );
  const grouped = items.some((r) => r.label.includes("|"));
  // A single ring writes the value after the name (`singleRingWedges`).
  const outer = items.map((r) => (grouped ? labelOf(r.label) : nameBeside(r.label, formatNumber(r.value, fmt))));
  const ring = ringGeometry(cfg, style, decor, outer, grouped);

  const nodes: SceneNode[] = [];
  const titleN = titleNode(cfg, style);
  if (titleN) nodes.push(titleN);

  const ctx: RingCtx = { cfg, style, decor, ring, nodes, outside: [], thin: [] };
  if (grouped) groupedWedges(ctx, items, total, palette);
  else singleRingWedges(ctx, items, total, (i) => data.series[0]?.colors?.[i] ?? paletteColor(palette, i), fmt);

  const dropped = fitOutsideLabels(ctx.outside, style.fontSize);
  const standing = ctx.outside.filter((l) => !dropped.has(l.node));
  nameThinSlices(ctx, standing);
  airAcrossMiddle(standing, cfg.width);
  const out = dropped.size ? nodes.filter((n) => !dropped.has(n as TextNode)) : nodes;

  const { cx, cy, r } = ring;
  const markAt: LayoutAnchors["markAt"] = data.categories.map(() => undefined);
  for (const w of nodes) {
    const slice = w.kind === "wedge" && /^slice-(\d+)$/.exec(w.name ?? "");
    if (slice) markAt[Number(slice[1])] = polar(cx, cy, (w.r + (w.innerR ?? 0)) / 2, (w.startAngle + w.endAngle) / 2);
  }
  return {
    nodes: out,
    anchors: {
      categoryX: data.categories.map(() => cx),
      categoryWidth: data.categories.map(() => r),
      columnTop: data.categories.map(() => cy - r),
      markAt,
      columnValue: data.categories.map((_, c) => data.series[0]?.values[c] ?? 0),
      baselineY: cy,
      plot: { x: cx - r, y: cy - r, w: r * 2, h: r * 2 },
    },
  };
}
