import type { ChartConfig, ChartStyle, Decorations } from "../types";
import { contrastInk, polar, textWidth, type SceneNode, type TextNode } from "../scene";
import { clipToWidth } from "../elements";
import { formatNumber, resolveFormat } from "../format";
import { lerpColor } from "../color";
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
}

const norm = (a: number) => ((a % 360) + 360) % 360;
const groupOf = (label: string) => (label.includes("|") ? label.split("|")[0].trim() : "");
const labelOf = (label: string) => (label.includes("|") ? label.split("|").slice(1).join("|").trim() : label);

/** The fraction of the chart font every sunburst label starts from. */
const LABEL_SCALE = 0.85;

/** The most of the frame the outer names may take beside the ring: the ring gets the rest (but never under six font sizes). */
const OUTER_LABEL_SHARE = 0.3;

/**
 * The ring's centre and radii for this frame.
 *
 * Reserves what the OUTER labels actually occupy, not a fixed guess. They sit
 * at radius r + fs*0.7 in a box fs*1.4 tall and as wide as their text, so the
 * old fs*0.5 vertical / fs*4 horizontal margins were always short: the stock
 * sample put its bottom label at y 295-309 on a 300pt canvas, and a long side
 * label ate the entire left margin.
 */
function ringGeometry(cfg: ChartConfig, style: ChartStyle, decor: Decorations, items: Item[], grouped: boolean): Ring {
  const fs = style.fontSize;
  const titleH = titleHeight(cfg, style);
  const footH = footnoteH(cfg, style, decor);
  // Fitted so the ring's CENTRE and RADIUS both come off a positive box: on a
  // frame too short for its title and footnote the raw height goes negative,
  // which puts the centre below the bottom of the chart.
  const box = fitPlot(cfg, { x: 0, y: titleH, w: cfg.width, h: cfg.height - titleH - footH });
  const cx = box.x + box.w / 2;
  const cy = box.y + box.h / 2;
  const outerLabels = decor.segmentLabels ? items.map((r0) => labelOf(r0.label)) : [];
  // Bounded, so one long name does not squeeze the ring to a dot: `placeLabel` cuts it to the room it has.
  const labelW = Math.min(
    Math.max(cfg.width * OUTER_LABEL_SHARE, fs * 6),
    outerLabels.reduce((m, t) => Math.max(m, textWidth(t, fs * LABEL_SCALE) + 4), 0),
  );
  // Only the label's own half-height clears the canvas edge; the rest of the box
  // is centred on the label anchor.
  const marginY = outerLabels.length ? fs * 1.4 : fs * 0.5;
  const marginX = outerLabels.length ? labelW + fs * 0.9 : fs * 4;
  const rWant = Math.min(box.w / 2 - marginX, box.h / 2 - marginY);
  // The 20pt floor keeps a ring visible on an ordinary chart, and like the
  // tilemap's tile floor and the radar's web it yields to the frame: honouring
  // it where `rWant` is smaller spends the margins reserved just above, and the
  // outer labels then run past the edge — 13pt below a 300x60 chart. A small
  // ring is still a ring; a label drawn off the chart is not there at all.
  const r = Math.max(1, rWant);
  const rInner = r * 0.32;
  return {
    cx,
    cy,
    r,
    rInner,
    rMid: grouped ? r * 0.6 : rInner,
    // Those margins are the whole of what an OUTSIDE label has to sit in. When the
    // floor has to override the fit there is no margin left, so the outer ring of
    // labels is dropped rather than drawn off the frame. Inside labels are bounded
    // by the wedge they sit on and are unaffected.
    outerLabelsFit: rWant >= 1,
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
 * Size and place one label — or answer null when it is not drawn.
 *
 * An OUTSIDE label runs away from the ring edge with nothing to stop it — the
 * same defect the pie's slice labels had, in the same shape. Clipped to the room
 * actually there between the ring and the frame.
 *
 * Both kinds are also bounded by their own WEDGE, which neither was: an inside
 * label was drawn verbatim at the ring font, so a group name wider than its arc
 * ran into the next group's, and an outside label sat as tall as the font
 * whatever the arc under it could carry. Twenty of the 237 overlapping text
 * pairs a sweep found were these two labels.
 *
 * Inside, the bound is the CHORD of the wedge at the label's radius, exactly as
 * the pie's inside labels take. Outside, it is the ARC each label gets at its
 * own radius, which is what separates it from its neighbours.
 */
function placeLabel(ctx: RingCtx, spec: LabelSpec): OutsideLabel | null {
  const { cfg, decor, ring } = ctx;
  const fs = ctx.style.fontSize;
  const { rr, midAngle, text, color, name, outside, spanDeg, band = Infinity } = spec;
  if (!decor.segmentLabels) return null;
  if (outside && !ring.outerLabelsFit) return null;
  const p = polar(ring.cx, ring.cy, rr, midAngle);
  const rightHalf = norm(midAngle) < 180;
  const arc = (2 * Math.PI * rr * Math.min(360, Math.max(0, spanDeg))) / 360;
  const chord = 2 * rr * Math.sin((Math.min(spanDeg, 180) * Math.PI) / 360);
  // An inside label is bounded sideways by its own wedge and vertically by
  // nothing at all, and it is centred on a point the ring's own geometry
  // chose — so at 32pt on an 80x60 chart a group name reached 12pt below the
  // foot of the chart. The room it has is what lies between its anchor and
  // the nearer edge, doubled because the ink is centred on that anchor, and a
  // band that cannot carry a readable name loses it: the answer the outer
  // ring's own margin already gives. The ratio is the label's own ink, which
  // hangs 0.57 of a font size below its anchor against 0.44 above — measured
  // from the box this function builds, not guessed at: 1.05 left 0.7pt of a
  // descender outside the chart.
  //
  // NOT the ring's thickness, which was tried and is wrong: an inside label
  // may legitimately stand a little proud of its band — `a sunburst keeps its
  // INSIDE labels when the outer ring will not fit` is that case, and the
  // radial bound dropped exactly the labels that gate exists to protect.
  let lf = outside
    ? Math.min(fs * LABEL_SCALE, arc / 1.4)
    : Math.min(
        bandFontSize(fs * LABEL_SCALE, 2 * Math.min(p.y, cfg.height - p.y), 1.15),
        // …and by the RING it sits in, which is what separates one inside
        // label from the next: two group names on a 300x60 chart at 8pt sat
        // 5.4pt apart with 5.9pt of ink. Measured on the ink rather than on
        // the box (1.4 was tried and drops labels a roomier chart can carry —
        // an inside label may stand a little proud of its band).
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
  const shown = clipToWidth(text, lf, room);
  if (!outside && !shown) return null;
  const w = textWidth(shown, lf) + 4;
  const node: TextNode = {
    kind: "text",
    x: outside ? (rightHalf ? p.x : p.x - w) : p.x - w / 2,
    // As a RATIO of the unshrunk size, so the box and the font move together
    // and the geometry is byte-identical when nothing needed shrinking. The
    // radar's ticks were written the other way once and moved three showcase
    // slides on charts that needed no change at all.
    y: p.y - fs * 0.7 * lfScale,
    w,
    h: fs * 1.4 * lfScale,
    text: shown,
    fontSize: lf,
    color,
    align: outside ? (rightHalf ? "left" : "right") : "center",
    valign: "middle",
    name,
  };
  return { node, text, color, rightHalf, px: p.x, cy: p.y, room };
}

/**
 * Place a label and add it to the scene.
 *
 * An outside label is fitted to its own wedge's ARC by `placeLabel`, and that
 * says nothing about where the NEIGHBOUR's midpoint falls: a wide wedge beside a
 * narrow one earns a tall label and still sits close to it. Every outside label
 * is on one circle, so `fitOutsideLabels` can fit each to the vertical gap it
 * actually has once they are all placed — which is why they are kept.
 */
function addLabel(ctx: RingCtx, spec: LabelSpec): void {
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
        color: contrastInk(gColor),
        name: `group-label-${gi}`,
        outside: false,
        spanDeg: span,
        band: rMid - rInner,
      });
    let a2 = angle;
    g.members.forEach((m, mi) => {
      const mspan = (m.value / g.total) * span;
      const mColor = lerpColor(gColor, style.background, 0.16 + 0.12 * (mi % 4));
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
      if (mspan >= 12)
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
    if (span >= 12)
      addLabel(ctx, {
        rr: ring.r + fs * 0.7,
        midAngle: angle + span / 2,
        text: `${m.label} ${formatNumber(m.value, fmt)}`,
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

/**
 * Fit every outside label to the vertical gap it actually has, shrinking the
 * nodes in place; returns the ones that had to go.
 *
 * Each was already bounded by its OWN wedge's arc, which is blind to where the
 * neighbour's midpoint falls — a wide wedge beside a narrow one earns a tall
 * label and still sits close to it. That left adjacent labels grazing by 0.3
 * to 1.0pt at 120x90 and 300x60: inside the frame, so no overflow gate could
 * see it, and the only overlaps left at the default font once every other
 * shape had been fixed.
 *
 * The gap between two neighbours has to carry HALF of each label's ink, so
 * sizing both to `gap / INK_RATIO` makes the two half-heights sum to exactly
 * the gap. `SNUG` takes it just inside that. Below the floor the label is
 * dropped, which is the answer the ring, radar, tilemap and pie reservations
 * already give when the room cannot be met — a label drawn through its
 * neighbour is not readable anyway.
 *
 * Sides are independent: a left label and a right label never meet, and
 * pooling them would shrink labels that have no neighbour near them.
 */
function fitOutsideLabels(outside: OutsideLabel[], fs: number): Set<TextNode> {
  const dropped = new Set<TextNode>();
  for (const side of [true, false]) {
    const mine = outside.filter((l) => l.rightHalf === side).sort((a, b) => a.cy - b.cy);
    for (let i = 1; i < mine.length; i++) {
      const prev = mine[i - 1];
      const cur = mine[i];
      const gap = cur.cy - prev.cy;
      const need = (prev.node.fontSize + cur.node.fontSize) / 2;
      if (need * INK_RATIO <= gap) continue;
      const fit = (gap / INK_RATIO) * SNUG;
      // Past the floor, shrinking cannot separate them, so one has to go — but
      // only ONE. Dropping both loses a label the survivor's room could have
      // carried, and the smaller font is the narrower wedge, i.e. the smaller
      // share of the data. Its neighbour keeps its size: with this one gone
      // there is nothing left for it to collide with.
      if (fit < MIN_LABEL_FS) {
        dropped.add((prev.node.fontSize <= cur.node.fontSize ? prev : cur).node);
        continue;
      }
      for (const l of [prev, cur]) {
        if (l.node.fontSize <= fit) continue;
        // Re-clip at the new size: a smaller font fits more characters into the
        // same horizontal room, so keeping the old string would drop text the
        // label now has space for.
        const scale = fit / (fs * LABEL_SCALE);
        l.node.fontSize = fit;
        l.node.text = clipToWidth(l.text, fit, l.room);
        l.node.w = textWidth(l.node.text, fit) + 4;
        // Re-anchored from the ring point, not nudged from the old box: a
        // right-aligned label's x is `px - w`, so a narrower box moves it.
        l.node.x = l.rightHalf ? l.px : l.px - l.node.w;
        l.node.y = l.cy - fs * 0.7 * scale;
        l.node.h = fs * 1.4 * scale;
      }
    }
  }
  return dropped;
}

/**
 * Sunburst: a two-ring hierarchical pie. Categories named "Group | Item" put
 * the groups on the inner ring (angular span ∝ group total) and their items on
 * the outer ring (sub-spans within the parent). Without "|" it degrades to a
 * single-ring doughnut. Wedges render everywhere (triangle fans in the add-in).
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
  const ring = ringGeometry(cfg, style, decor, items, grouped);

  const nodes: SceneNode[] = [];
  const titleN = titleNode(cfg, style);
  if (titleN) nodes.push(titleN);

  const ctx: RingCtx = { cfg, style, decor, ring, nodes, outside: [] };
  if (grouped) groupedWedges(ctx, items, total, palette);
  else singleRingWedges(ctx, items, total, (i) => data.series[0]?.colors?.[i] ?? paletteColor(palette, i), fmt);

  const dropped = fitOutsideLabels(ctx.outside, style.fontSize);
  const out = dropped.size ? nodes.filter((n) => !dropped.has(n as TextNode)) : nodes;

  const { cx, cy, r } = ring;
  return {
    nodes: out,
    anchors: {
      categoryX: items.map(() => cx),
      categoryWidth: items.map(() => r),
      columnTop: items.map(() => cy - r),
      columnValue: data.categories.map((_, c) => data.series[0]?.values[c] ?? 0),
      baselineY: cy,
      plot: { x: cx - r, y: cy - r, w: r * 2, h: r * 2 },
    },
  };
}
