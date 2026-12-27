import type { ChartConfig, ChartStyle, Decorations } from "../types";
import { contrastInk, extraLinesHeight, lineCount, type SceneNode } from "../scene";
import { formatNumber, resolveFormat } from "../format";
import { lerpColor } from "../color";
import { MIN_LABEL_FS, fitPlot, footnoteH, titleHeight, titleNode, widestLine } from "./frame";
import type { LayoutResult } from "./column";
import { PALETTE, paletteColor } from "../style";
import { pushAll } from "../agg";

interface Rect {
  x: number;
  y: number;
  w: number;
  h: number;
}

/**
 * Worst aspect ratio in a candidate row (Bruls et al. squarified treemap).
 * Takes the row's max/min/sum directly so the caller can carry them incrementally
 * as the row grows — instead of re-slicing and re-scanning the row each step,
 * which made packing one strip O(L²) in allocations and comparisons.
 */
function worst(mx: number, mn: number, side: number, sum: number): number {
  const s2 = sum * sum;
  const side2 = side * side;
  return Math.max((side2 * mx) / s2, s2 / (side2 * mn));
}

/**
 * Squarified layout: pack `items` (each with an `area` already scaled to fill
 * `rect`) into rectangles whose aspect ratios stay close to 1. Returns a rect
 * per item, keyed by the item's `key`.
 */
function squarify<T extends { area: number; key: number }>(items: T[], rect: Rect): Map<number, Rect> {
  const out = new Map<number, Rect>();
  let { x, y, w: dx, h: dy } = rect;
  let i = 0;
  while (i < items.length) {
    const side = Math.min(dx, dy) || 1;
    let end = i + 1;
    let rowArea = items[i].area;
    // Carry the row's running max/min/sum; adding an item only folds in one value.
    let rowMax = items[i].area;
    let rowMin = items[i].area;
    while (end < items.length) {
      const a = items[end].area;
      const next = rowArea + a;
      const withNext = worst(Math.max(rowMax, a), Math.min(rowMin, a), side, next);
      const without = worst(rowMax, rowMin, side, rowArea);
      if (withNext <= without) {
        rowArea = next;
        rowMax = Math.max(rowMax, a);
        rowMin = Math.min(rowMin, a);
        end++;
      } else break;
    }
    const thickness = rowArea / side;
    let off = 0;
    for (let t = i; t < end; t++) {
      const len = items[t].area / (thickness || 1);
      out.set(
        items[t].key,
        dx >= dy ? { x, y: y + off, w: thickness, h: len } : { x: x + off, y, w: len, h: thickness },
      );
      off += len;
    }
    if (dx >= dy) {
      x += thickness;
      dx -= thickness;
    } else {
      y += thickness;
      dy -= thickness;
    }
    i = end;
  }
  return out;
}

/**
 * The size a label is drawn at in a box `room` wide: `drawnFs` while it fits,
 * shrunk half a point at a time while it does not but never below
 * `MIN_LABEL_FS`, and ZERO — no label — when it still overruns, or when there is
 * no room at all. Measured in the weight it is drawn in (`bold`).
 *
 * Written for the group header, which used to be gated on the cell's HEIGHT only
 * and drawn at `drawnFs` whatever the width. Squarify gives a small group a tall,
 * narrow column: a 3-of-523 group at 480x300 was 4.1pt wide, and "LATAM" — 26.1pt
 * of bold ink in a box -0.9pt wide — was printed across the next group's
 * "Americas" header. A tile's own name is fitted the same way (`tileText`). A
 * label that fits comes back at `drawnFs`, so a chart whose labels fit is laid out
 * exactly as before.
 */
function fitFs(text: string, drawnFs: number, room: number, bold: boolean): number {
  const fits = (f: number) => widestLine(text, f, bold) <= room;
  let f = drawnFs;
  while (f - 0.5 >= MIN_LABEL_FS && !fits(f)) f -= 0.5;
  return room > 0 && fits(f) ? f : 0;
}

/**
 * The name and value printed inside a tile `r`, `roomH` tall below any header:
 * the name at the top in bold, the value on the line under it.
 *
 * WHICH TILES CARRY A NAME IS DECIDED AS IT ALWAYS WAS — its REGULAR width at
 * `fs * 0.85` within `r.w - 4`, and room for two lines — but the name is then
 * drawn BOLD in a box `r.w - 6` wide, and nothing measured it there. Bold runs
 * 0.58em to regular's 0.54, so a name that passed the gate by a hair was drawn up
 * to 2pt plus 7% of its own width past its box, and tiles are packed edge to edge:
 * at 320x200 and a 14pt chart font "Enterprise software" was 131.1pt of bold ink
 * in a 122.6pt box, printed 5.6pt into the "Consumer devices" tile beside it.
 * Neither renderer clips a text box, so that ink lands on the neighbour.
 *
 * The name is now fitted bold to the box it is drawn in, as a group header is
 * (`fitFs`): shrunk while it overruns, dropped below `MIN_LABEL_FS`. The gate is
 * kept as the rule for which tiles are named because measuring it bold instead
 * would have DROPPED those names — at that 320x200 chart both of them, leaving a
 * treemap with no names at all, where both fit at 10.9pt for 11.9 — and loosening
 * it would name tiles that were correctly left bare. A name that fits comes back
 * at `fs * 0.85`, so a chart whose names fit is drawn exactly as before.
 *
 * THE VALUE UNDER IT WAS NEVER MEASURED AT ALL: drawn at `fs * 0.8` in the same
 * box whenever the tile was tall enough for a second line, however long the
 * number. A one-letter name gets a tile as narrow as the letter, and its number
 * does not shrink with it: at 320x200 and 14pt, "F" over "120,000,000" put 66.5pt
 * of ink in a 30.9pt box, 32.6pt across the tile beside it. Where such a tile
 * sat at the chart's right edge (240x160, 12pt) the frame clip cut the same
 * number to "120,000,0…" instead, which reads as a different one.
 *
 * It is fitted ON ITS OWN, regular as it is drawn, shrunk to `MIN_LABEL_FS` and
 * dropped below that with the name kept. Not shrunk together with the name: the
 * name fits by itself and is what says which tile this is, and tying its size to
 * the length of a number would shrink a line that is right to make room in one
 * below it. The two lines sit at fixed offsets from the tile's top, so a smaller
 * second line moves nothing. A value that fits comes back at `fs * 0.8`.
 */
function tileText(
  r: Rect,
  text: string,
  valText: string,
  ink: string,
  fs: number,
  roomH: number,
  top: number,
  name: string,
): SceneNode[] {
  // A name with a line break (Alt+Enter in a datasheet cell) is taller than one
  // line: the room gate, the label box and the value line under it all take the
  // lines past the first. A one-line name adds exactly 0 and keeps every number.
  const lines = lineCount(text);
  if (r.w - 4 < widestLine(text, fs * 0.85, false) || roomH < fs * 2.2 + extraLinesHeight(lines, fs * 0.85)) return [];
  const labelFs = fitFs(text, fs * 0.85, r.w - 6, true);
  if (labelFs === 0) return [];
  const extra = extraLinesHeight(lines, labelFs);
  const out: SceneNode[] = [
    {
      kind: "text",
      x: r.x + 3,
      y: top + 2,
      w: r.w - 6,
      h: fs * 1.3 + extra,
      text,
      fontSize: labelFs,
      bold: true,
      color: ink,
      align: "left",
      valign: "top",
      name: `${name}-label`,
    },
  ];
  const valueFs = roomH >= fs * 3.4 + extra ? fitFs(valText, fs * 0.8, r.w - 6, false) : 0;
  if (valueFs > 0)
    out.push({
      kind: "text",
      x: r.x + 3,
      y: top + fs * 1.4 + extra,
      w: r.w - 6,
      h: fs * 1.3,
      text: valText,
      fontSize: valueFs,
      color: ink,
      align: "left",
      valign: "top",
      name: `${name}-value`,
    });
  return out;
}

/**
 * Treemap: one series, area ∝ value. Categories named "Group | Item" nest into
 * two levels — groups are squarified first, then each group's items within its
 * cell. Renders as native rects (no freeform paths needed).
 */
export function layoutTreemap(cfg: ChartConfig, style: ChartStyle, decor: Decorations): LayoutResult {
  const { data } = cfg;
  const fs = style.fontSize;
  const palette = cfg.style?.palette ?? PALETTE;
  const raw = data.categories.map((c, i) => ({ label: c, value: Math.max(0, data.series[0]?.values[i] ?? 0), i }));
  const items = raw.filter((r) => r.value > 0);
  const total = items.reduce((a, r) => a + r.value, 0) || 1;
  const fmt = resolveFormat(
    items.map((r) => r.value),
    cfg.numberFormat,
  );

  const titleH = titleHeight(cfg, style);
  const footH = footnoteH(cfg, style, decor);
  const plot: Rect = fitPlot(cfg, { x: 2, y: titleH + 2, w: cfg.width - 4, h: cfg.height - titleH - footH - 4 });

  const nodes: SceneNode[] = [];
  const titleN = titleNode(cfg, style);
  if (titleN) nodes.push(titleN);

  // "Group | Item" → two levels; otherwise a flat treemap.
  const grouped = items.some((r) => r.label.includes("|"));
  const groupOf = (label: string) => (label.includes("|") ? label.split("|")[0].trim() : "");
  const labelOf = (label: string) => (label.includes("|") ? label.split("|").slice(1).join("|").trim() : label);

  const drawTile = (r: Rect, fill: string, label: string, value: number, name: string, headerH = 0) => {
    nodes.push({
      kind: "rect",
      x: r.x,
      y: r.y,
      w: Math.max(0, r.w - 1),
      h: Math.max(0, r.h - 1),
      fill,
      stroke: style.background,
      strokeWidth: 1,
      name,
    });
    if (!decor.segmentLabels) return;
    const ink = contrastInk(fill);
    pushAll(nodes, tileText(r, `${label}`, formatNumber(value, fmt), ink, fs, r.h - headerH, r.y + headerH, name));
  };

  if (!grouped) {
    const sorted = items.map((r, k) => ({ ...r, key: k })).sort((a, b) => b.value - a.value);
    const scale = (plot.w * plot.h) / total;
    const rects = squarify(
      sorted.map((r) => ({ area: r.value * scale, key: r.key })),
      plot,
    );
    sorted.forEach((r) => {
      const rect = rects.get(r.key);
      if (rect)
        drawTile(rect, data.series[0]?.colors?.[r.i] ?? paletteColor(palette, r.i), r.label, r.value, `tile-${r.i}`);
    });
  } else {
    // Level 1: squarify the groups (by total), preserving first-seen order.
    const groups: { name: string; total: number; members: typeof items; gi: number }[] = [];
    for (const r of items) {
      const g = groupOf(r.label);
      let entry = groups.find((e) => e.name === g);
      if (!entry) {
        entry = { name: g, total: 0, members: [], gi: groups.length };
        groups.push(entry);
      }
      entry.total += r.value;
      entry.members.push(r);
    }
    const gscale = (plot.w * plot.h) / total;
    const grects = squarify(
      groups.map((g) => ({ area: g.total * gscale, key: g.gi })),
      plot,
    );
    const headerH = fs * 1.5;
    groups.forEach((g) => {
      const gr = grects.get(g.gi);
      if (!gr) return;
      const gColor = paletteColor(palette, g.gi);
      // Group header band + border.
      nodes.push({
        kind: "rect",
        x: gr.x,
        y: gr.y,
        w: Math.max(0, gr.w - 1),
        h: Math.max(0, gr.h - 1),
        fill: lerpColor(style.background, gColor, 0.14),
        stroke: gColor,
        strokeWidth: 1,
        name: `group-${g.gi}`,
      });
      // THE HEADER IS DRAWN ONLY IF THE CELL CAN HOLD IT. A group is squarified by
      // its share, so a small one is a hairline strip — 0.04pt at the foot of the
      // chart for a 0.01% group — and its header (a box `headerH` tall at the
      // cell's top) and its tiles (below that box) were placed regardless: the
      // label stood 14pt under the canvas and, between 5 and 14pt, ran down over
      // the next group's own header. Hairline cells draw no header and tile the
      // whole cell instead, so what a thin group has to say is its tiles, which the
      // flat path already draws that way.
      //
      // AND ONLY IF ITS NAME FITS THE CELL'S WIDTH — see `fitFs`. A group
      // whose name does not fit even at the floor is tiled whole, the same way.
      const room = gr.w - 6;
      const headerFs = gr.h >= headerH + 2 && g.name.trim() ? fitFs(g.name, fs * 0.9, room, true) : 0;
      const headed = headerFs > 0;
      if (headed)
        nodes.push({
          kind: "text",
          x: gr.x + 3,
          y: gr.y + 1,
          w: room,
          h: headerH,
          text: g.name,
          fontSize: headerFs,
          bold: true,
          color: style.text,
          align: "left",
          valign: "middle",
          name: `group-label-${g.gi}`,
        });
      // Level 2: squarify this group's members within the cell below the header.
      const inner: Rect = headed
        ? { x: gr.x + 2, y: gr.y + headerH, w: Math.max(1, gr.w - 4), h: Math.max(1, gr.h - headerH - 2) }
        : { x: gr.x + 1, y: gr.y + 1, w: Math.max(1, gr.w - 2), h: gr.h - 2 };
      // A cell thinner than its own gaps has no room for a tile: the group's outline
      // is all there is, and a zero-area tile is not an input `squarify` is for.
      if (inner.h < 1) return;
      const sorted = g.members.map((r, k) => ({ ...r, key: k })).sort((a, b) => b.value - a.value);
      const iscale = (inner.w * inner.h) / (g.total || 1);
      const rects = squarify(
        sorted.map((r) => ({ area: r.value * iscale, key: r.key })),
        inner,
      );
      sorted.forEach((r, k) => {
        // squarify keys its rects by the item's own key (the pre-sort index), so
        // look up by r.key — using the post-sort loop index handed each tile the
        // rectangle sized for a different member's value whenever the group's
        // members weren't already in descending order.
        const rect = rects.get(r.key);
        if (rect)
          drawTile(
            rect,
            lerpColor(gColor, style.background, 0.15 + 0.12 * (k % 4)),
            labelOf(r.label),
            r.value,
            `tile-${r.i}`,
          );
      });
    });
  }

  return {
    nodes,
    anchors: {
      categoryX: raw.map(() => plot.x + plot.w / 2),
      categoryWidth: raw.map(() => plot.w),
      columnTop: raw.map(() => plot.y),
      columnValue: raw.map((r) => r.value),
      baselineY: plot.y + plot.h,
      plot,
    },
  };
}
