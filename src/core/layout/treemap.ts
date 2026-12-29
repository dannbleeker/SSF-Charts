import type { ChartConfig, ChartStyle, Decorations, LayoutAnchors } from "../types";
import { contrastInk, ellipsize, extraLinesHeight, lineCount, type SceneNode } from "../scene";
import { formatNumber, resolveFormat } from "../format";
import { lerpColor, flatOver } from "../color";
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
 * Worst aspect ratio in a candidate row (Bruls et al. squarified treemap). Takes the row's max/min/sum directly so the
 * caller can carry them incrementally as the row grows, instead of re-scanning the row each step.
 */
function worst(mx: number, mn: number, side: number, sum: number): number {
  const s2 = sum * sum;
  const side2 = side * side;
  return Math.max((side2 * mx) / s2, s2 / (side2 * mn));
}

/**
 * Squarified layout: pack `items` (each with an `area` already scaled to fill `rect`) into rectangles whose aspect
 * ratios stay close to 1. Returns a rect per item, keyed by the item's `key`.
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
 * The size a label is drawn at in a box `room` wide: `drawnFs` while it fits, shrunk half a point at a time while it
 * does not but never below `MIN_LABEL_FS`, and ZERO (no label) when it still overruns or there is no room at all.
 * Measured in the weight it is drawn in (`bold`). Squarify gives a small group a tall, narrow column, so a header
 * gated on height alone would print across the next group's header. A label that fits comes back at `drawnFs`, so a
 * chart whose labels fit is laid out exactly as before.
 */
function fitFs(text: string, drawnFs: number, room: number, bold: boolean): number {
  const fits = (f: number) => widestLine(text, f, bold) <= room;
  let f = drawnFs;
  while (f - 0.5 >= MIN_LABEL_FS && !fits(f)) f -= 0.5;
  return room > 0 && fits(f) ? f : 0;
}

/** The narrowest box a name is cut to rather than left out, in font sizes: some seven letters and the ellipsis. */
const CUT_ROOM = 5;

/** A name as it is written in a box `room` wide, and its size: whole where `fitFs` finds one, else cut with an ellipsis where that leaves something to read, else none (0). */
function fitName(text: string, drawnFs: number, room: number): { text: string; size: number } {
  const size = fitFs(text, drawnFs, room, true);
  if (size > 0 || !(room >= drawnFs * CUT_ROOM)) return { text, size };
  return { text: ellipsize(text, drawnFs, true, room), size: drawnFs };
}

/**
 * The name and value printed inside a tile `r`, `roomH` tall below any header: the name at the top in bold, the value
 * on the line under it.
 *
 * WHICH TILES CARRY A NAME is decided by its REGULAR width at `fs * 0.85` within `r.w - 4`, and room for two lines.
 * The name is then drawn BOLD in a box `r.w - 6` wide, which is wider ink than the gate measured, and tiles are packed
 * edge to edge (neither renderer clips a text box), so the name is fitted bold to its box with `fitFs`: shrunk while
 * it overruns, and below `MIN_LABEL_FS` cut with an ellipsis or, in a tile too narrow for that, dropped (`fitName`). The gate stays as the rule for which tiles are named, because measuring
 * it bold would drop names that fit at a smaller size, and loosening it would name tiles correctly left bare.
 *
 * THE VALUE UNDER IT is fitted ON ITS OWN, regular as drawn, shrunk to `MIN_LABEL_FS` and dropped below that with the
 * name kept: a one-letter name gets a tile as narrow as the letter, and its number does not shrink with it. Not
 * shrunk together with the name, which fits by itself and says which tile this is. The two lines sit at fixed offsets
 * from the tile's top, so a smaller second line moves nothing.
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
  // A name with a line break (Alt+Enter in a datasheet cell) is taller than one line: the room gate, the label box and
  // the value line under it all take the lines past the first. A one-line name adds exactly 0.
  const lines = lineCount(text);
  const wide = r.w - 6 >= fs * 0.85 * CUT_ROOM || r.w - 4 >= widestLine(text, fs * 0.85, false);
  if (!wide || roomH < fs * 2.2 + extraLinesHeight(lines, fs * 0.85)) return [];
  const { text: shown, size: labelFs } = fitName(text, fs * 0.85, r.w - 6);
  if (labelFs === 0) return [];
  const extra = extraLinesHeight(lines, labelFs);
  const out: SceneNode[] = [
    {
      kind: "text",
      x: r.x + 3,
      y: top + 2,
      w: r.w - 6,
      h: fs * 1.3 + extra,
      text: shown,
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
 * Treemap: one series, area ∝ value. Categories named "Group | Item" nest into two levels: groups are squarified
 * first, then each group's items within its cell. Renders as native rects.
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

  const markAt: LayoutAnchors["markAt"] = raw.map(() => undefined);
  const drawTile = (r: Rect, fill: string, label: string, value: number, i: number) => {
    const name = `tile-${i}`;
    markAt[i] = { x: r.x + r.w / 2, y: r.y + r.h / 2 };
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
    const ink = contrastInk(fill, style.background);
    pushAll(nodes, tileText(r, `${label}`, formatNumber(value, fmt), ink, fs, r.h, r.y, name));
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
      if (rect) drawTile(rect, data.series[0]?.colors?.[r.i] ?? paletteColor(palette, r.i), r.label, r.value, r.i);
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
        fill: lerpColor(style.background, flatOver(gColor, style.background), 0.14),
        stroke: gColor,
        strokeWidth: 1,
        name: `group-${g.gi}`,
      });
      // THE HEADER IS DRAWN ONLY IF THE CELL CAN HOLD IT. A group is squarified by its share, so a small one is a
      // hairline strip, and a header (a box `headerH` tall at the cell's top) placed regardless would stand under the
      // canvas or run over the next group's header. Hairline cells draw no header and tile the whole cell instead.
      // AND ONLY IF ITS NAME FITS THE CELL'S WIDTH, whole or cut (`fitName`); a group too narrow for either is
      // tiled whole, the same way.
      const room = gr.w - 6;
      const header = fitName(g.name, fs * 0.9, room);
      const headed = gr.h >= headerH + 2 && !!g.name.trim() && header.size > 0;
      if (headed)
        nodes.push({
          kind: "text",
          x: gr.x + 3,
          y: gr.y + 1,
          w: room,
          h: headerH,
          text: header.text,
          fontSize: header.size,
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
        // squarify keys its rects by the item's own key (the pre-sort index), so look up by r.key: the post-sort loop
        // index would hand each tile the rectangle sized for another member.
        const rect = rects.get(r.key);
        if (rect)
          drawTile(
            rect,
            lerpColor(flatOver(gColor, style.background), style.background, 0.15 + 0.12 * (k % 4)),
            labelOf(r.label),
            r.value,
            r.i,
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
      markAt,
      columnValue: raw.map((r) => r.value),
      baselineY: plot.y + plot.h,
      plot,
    },
  };
}
