/**
 * Where a combo chart's line names stand: beside the line's last point, in the gutter shared with the column names, or
 * spread with them.
 */
import type { ChartConfig, ChartStyle, Decorations, LayoutAnchors } from "../types";
import { extraLinesHeight, lineCount, textWidth, type LineNode, type SceneNode, type TextNode } from "../scene";
import { clipToWidth } from "../elements";
import { type Box, MAX_NUDGE_TRAVEL, nearestClearCentre, resolveLabelCollisions, tightBox } from "../collide";
import { footnoteH, nameGutter, titleInkBottom } from "./frame";
import { seriesLabelNodes, type GutterName } from "./column-names";
import { lineMeetsBox, MAX_SEPARATED } from "./line-labels";
import { maxOf, minOf, pushAll } from "../agg";

/**
 * Where a horizontal combo's line name sits relative to the line's last point: the y of its box.
 *
 * Below it by preference, and ABOVE when below runs past the foot of the canvas (neither PowerPoint renderer clips, so it
 * would land on whatever sits under the chart). Above rather than clamped, because a clamp put the name on the line's own
 * last point label, which cannot travel far from its mark to make room. Clamped only when the frame is too short for either.
 *
 * With a known row pitch it aims at the gutter between rows: each row carries a category name and a total centred on it, so
 * a name just under its point lands in the next row's numbers however small it is. The boundary between two rows is the
 * clear air, and that is a position, not a size.
 */
export function horizontalNameY(pointY: number, fs: number, canvasH: number, rowPitch = 0, more = 0): number {
  const boxH = fs * 1.4 + more;
  // Half a row down lands on the boundary between rows; with no pitch, `fs * 0.9` below the point.
  const below = pointY + (rowPitch > 0 ? rowPitch / 2 - boxH / 2 : fs * 0.9);
  if (below >= 0 && below + boxH <= canvasH) return below;
  const above = pointY - (rowPitch > 0 ? rowPitch / 2 + boxH / 2 : fs * 0.9 + boxH);
  if (above >= 0) return above;
  return Math.max(0, Math.min(Math.max(0, below), canvasH - boxH));
}

/**
 * Where an UPRIGHT combo's line name sits relative to the line's last point: the y of its box, or null when there is no place.
 *
 * Above it by preference, below when above does not fit (as `horizontalNameY` flips). Null when neither fits, since a clamp
 * would land it on the title, and a name that reads as part of the title names nothing.
 */
export function uprightNameY(pointY: number, fs: number, canvasH: number, titleInk = 0, more = 0): number | null {
  const boxH = fs * 1.4 + more;
  const above = pointY - fs * 1.6 - more;
  // Clear of the title's ink, not merely of the canvas.
  if (above >= titleInk) return above;
  // Below the point, never higher than the title's ink: a point near the top of a squeezed plot is itself inside the title's band.
  const below = Math.max(pointY + fs * 0.2, titleInk);
  if (below + boxH <= canvasH) return below;
  // Neither fits.
  return null;
}

/**
 * Does the legend already name this series, with something other than the legend in the way of the name at the end of its
 * line? Then the name would be said twice, and it yields.
 */
export function legendNamesItAndSomethingIsInTheWay(
  nodes: SceneNode[],
  name: string,
  box: { x: number; y: number; w: number; h: number },
): boolean {
  const legendNamesIt = nodes.some(
    (n) => n.kind === "text" && /^legend-\d+$/.test(n.name ?? "") && String((n as TextNode).text ?? "") === name,
  );
  return (
    legendNamesIt &&
    nodes.some((n) => {
      // A line's own stretch through the name reads as struck out, and the legend still names it.
      if (n.kind === "line") return /^combo-line-/.test(n.name ?? "") && lineMeetsBox(n, box);
      if (n.kind !== "text") return false;
      const t = n as TextNode;
      if (!String(t.text ?? "").trim() || /^legend-/.test(t.name ?? "")) return false;
      const b = tightBox(t);
      return box.x < b.x + b.w && b.x < box.x + box.w && box.y < b.y + b.h && b.y < box.y + box.h;
    })
  );
}

/**
 * Where an upright combo's line name stands when its own spot has text in it: that spot if it is clear, otherwise the nearest
 * clear one UP OR DOWN the gutter within the settle pass's reach (`MAX_NUDGE_TRAVEL`), otherwise null (the name is homeless).
 *
 * Where the gutter is not merged (a secondary axis, a pareto, a 100% base) the name stands just above or below its line's last
 * point and knows nothing of the other texts in the strip: the column names, the secondary tick numbers, the other lines'
 * names. This finds it a place of its own.
 *
 * Tick numbers are obstacles first: a spot among them is preferred to a tick given up, because the axis is what makes the
 * line's values readable. Only when no spot clear of the ticks is near enough do they stop being obstacles, and the caller
 * then drops the ones the name stands on (a tick that cannot be labelled goes without its number).
 *
 * `limits` bound the name's own extent: the title's ink above, the foot of the plot below, and, tightened by the caller, the
 * names of the other lines already drawn, so the gutter reads in the order the lines end.
 */
export function uprightNameSlot(
  settled: TextNode[],
  drawn: ReturnType<typeof tightBox>[],
  naturalY: number,
  fs: number,
  lf: number,
  x0: number,
  x1: number,
  limits: { top: number; bottom: number },
  lines = 1,
): number | null {
  // The name's node is `fs * 1.4` tall with its text centred in it, so its centre is a fixed distance from its top at any
  // text size; the painted height is smaller when the name was shrunk.
  const toCentre = fs * 0.7 + extraLinesHeight(lines, fs) / 2;
  const painted = Math.min(fs * 1.4, lf * 1.25) + extraLinesHeight(lines, lf);
  for (const ticksBlock of [true, false]) {
    const c = nearestClearCentre(
      naturalY + toCentre,
      painted,
      x0,
      x1,
      limits.top,
      limits.bottom,
      [...settled.filter((t) => ticksBlock || t.name !== "secondary-axis").map(tightBox), ...drawn],
      fs * MAX_NUDGE_TRAVEL,
    );
    if (c != null) return c - toCentre;
  }
  return null;
}

/**
 * The line names an upright combo draws on its own, and the room they share: what `layoutCombo` asks of `uprightNameSlot`.
 *
 * `settled` is the strip as the settle pass will leave it, WITHOUT the line names: every other text on the chart, moved by
 * `resolveLabelCollisions` as it will be once the whole scene is built. A name placed in clear air at layout time is only
 * clear if what is around it stays where it was, and the column names do not: when the strip is full they climb into
 * whatever room is left above them. A name clear of this settled strip stays clear in the real pass, because that pass only
 * moves a label up and stops at the first step that clears what is settled.
 *
 * Computed once, from a copy, because the pass moves nodes in place. The point labels are left out because they settle after
 * the names and move around them.
 */
export function ownNamePlacer(nodes: SceneNode[], cfg: ChartConfig, style: ChartStyle, decor: Decorations) {
  /** The names drawn so far: where each line ended, which line it is, and where its name stands. */
  const drawn: { endY: number; li: number; box: ReturnType<typeof tightBox> }[] = [];
  let strip: TextNode[] | null = null;
  const settled = () =>
    (strip ??= (() => {
      const copy = nodes
        .filter((n) => !/^combo-(?:label|series-label)-\d+/.test(n.name ?? ""))
        .map((n) => (n.kind === "text" ? { ...n } : n));
      resolveLabelCollisions(copy, cfg.height);
      return copy.filter((n): n is TextNode => n.kind === "text" && !!String(n.text ?? "").trim());
    })());
  return {
    /**
     * Where line `li`, which ended at `endY`, may stand — in the order the lines
     * end — at the largest size from `from` down to `to` that has a place.
     */
    slot(natural: number, endY: number, li: number, name: string, from: number, to: number, lx: number, lw: number) {
      const above = (d: (typeof drawn)[number]) => d.endY < endY || (d.endY === endY && d.li < li);
      const limits = {
        top: Math.max(titleInkBottom(cfg, style), maxOf(drawn.filter(above).map((d) => d.box.y + d.box.h))),
        // Not into the footnote's band, which is added after the layouts are done.
        bottom: Math.min(
          cfg.height - footnoteH(cfg, style, decor),
          minOf(drawn.filter((d) => !above(d)).map((d) => d.box.y)),
        ),
      };
      for (let f = from; f >= to; f -= 0.5) {
        const x1 = lx + Math.min(lw, textWidth(clipToWidth(name, f, lw), f));
        const y = uprightNameSlot(
          settled(),
          drawn.map((d) => d.box),
          natural,
          style.fontSize,
          f,
          lx,
          x1,
          limits,
          lineCount(name),
        );
        if (y != null) return { y, f };
      }
      return null;
    },
    /** A name has been drawn: remember where, and take the tick numbers it stands on. */
    book(node: TextNode, endY: number, li: number): void {
      const box = tightBox(node);
      drawn.push({ endY, li, box });
      for (let i = nodes.length - 1; i >= 0; i--) {
        const t = nodes[i];
        if (t.name !== "secondary-axis" || t.kind !== "text") continue;
        const b = tightBox(t as TextNode);
        if (box.x < b.x + b.w && b.x < box.x + box.w && box.y < b.y + b.h && b.y < box.y + box.h) nodes.splice(i, 1);
      }
    },
  };
}

/**
 * Lays the right-hand gutter out again in one pass, with the line names in it, and says whether it was done.
 *
 * `layoutColumns` has already spread its own names down this strip and emitted them, knowing nothing of the lines. Those
 * nodes are removed and the strip is laid out again with every name in it.
 *
 * With `fallback` (the lines drew their own names and one found no room) a strip the spread cannot lay out is answered with
 * nothing for every name in it. That verdict is not taken for a chart whose column names are legible just because a line name
 * was homeless: this returns false and the column names and the lines' own names stay as they were.
 */
export function applyGutterSpread(
  nodes: SceneNode[],
  colCfg: ChartConfig,
  style: ChartStyle,
  decor: Decorations,
  anchors: LayoutAnchors,
  extras: GutterName[],
  fallback: boolean,
): boolean {
  // The anchors exist: the lines collected a name only for a base that published them.
  const gutter = seriesLabelNodes(
    colCfg,
    style,
    nameGutter(anchors.plot, colCfg, style, decor),
    anchors.seriesLabelAnchors!,
    extras,
  );
  if (fallback && !gutter.length) return false;
  for (let i = nodes.length - 1; i >= 0; i--) {
    const name = nodes[i].name ?? "";
    // The line names drawn on their own are laid out again with the rest.
    if (/^series-label-\d+$/.test(name) || (fallback && /^combo-series-label-\d+$/.test(name))) nodes.splice(i, 1);
  }
  pushAll(nodes, gutter);
  // The secondary strip shares this gutter, and its own rule ran before the lines existed, so it yields again to these
  // names: a tick that cannot be labelled inside the chart goes without its number.
  const gutterBoxes = gutter.flatMap((n) => (n.kind === "text" ? [tightBox(n)] : []));
  for (let i = nodes.length - 1; i >= 0; i--) {
    const n = nodes[i];
    if (n.name !== "secondary-axis" || n.kind !== "text") continue;
    const b = tightBox(n as TextNode);
    if (gutterBoxes.some((g) => b.x < g.x + g.w && g.x < b.x + b.w && b.y < g.y + g.h && g.y < b.y + b.h))
      nodes.splice(i, 1);
  }
  return true;
}

/** The size a sideways line's name is made no smaller than to find a place of its own. */
export const NAME_FLOOR = 6;

/**
 * A sideways line's name that a line runs through, or that lies on another text (a bar's number, a row's total, a category),
 * goes along its row to the nearest place clear of both, a quarter smaller at most: near its point, or else further along,
 * never nearer to another line than to its own. Where there is none it goes clear of the texts, a line across it or not, at
 * whatever size that takes, and it keeps the smallest size where there is no place at all.
 */
export function settleSidewaysNames(nodes: readonly SceneNode[], canvasW: number): void {
  const lines = nodes.filter((n): n is LineNode => n.kind === "line" && /^combo-line-/.test(n.name ?? ""));
  const texts = nodes.filter((n): n is TextNode => n.kind === "text" && !!n.text);
  const names = texts.filter((n) => /^combo-series-label-/.test(n.name ?? ""));
  if (names.length > MAX_SEPARATED) return;
  const boxes = new Map(texts.map((t) => [t, tightBox(t)]));
  for (const name of names) {
    const row = boxes.get(name)!;
    const across = lines.filter((l) => lineMeetsBox(l, { ...row, x: 0, w: canvasW }));
    const others: Box[] = [];
    boxes.forEach((o, t) => {
      if (t !== name && row.y < o.y + o.h && row.y + row.h > o.y) others.push(o);
    });
    const own = name.name!.replace("series-label", "line") + "-";
    const step = Math.max(1, name.fontSize / 24);
    const full = name.fontSize;
    const least = Math.min(NAME_FLOOR, full);
    const near = (box: Box) => box.w / 2 + name.fontSize * 3;
    const placed = [
      { strokes: across, floor: Math.max(least, full * 0.75), reach: near },
      { strokes: across, floor: Math.max(least, full * 0.75), reach: (box: Box) => box.w + name.fontSize * 2, own },
      { strokes: [], floor: least, reach: near },
    ].some(({ strokes, floor, reach, own }) => {
      for (let size = full; size >= floor; size -= step) {
        const box = tightBox({ ...name, fontSize: size });
        const by = (x: number) => !own || nearestIs(own, across, { ...box, x });
        const x = placeInRow(box, strokes, others, size, canvasW, reach(box), by);
        if (x === undefined) continue;
        name.fontSize = size;
        name.x += x - box.x;
        return true;
      }
      return false;
    });
    if (!placed) name.fontSize = least;
    boxes.set(name, tightBox(name));
  }
}

/** Is the line named `own…` the nearest of `lines`, which cross the row of `box`, to it? A far name is taken for the line beside it. */
function nearestIs(own: string, lines: LineNode[], box: Box): boolean {
  const far = (l: LineNode) => {
    const t = l.y1 === l.y2 ? 0 : Math.min(1, Math.max(0, (box.y + box.h / 2 - l.y1) / (l.y2 - l.y1)));
    const x = l.x1 + (l.x2 - l.x1) * t;
    return Math.max(box.x - x, x - box.x - box.w);
  };
  const mine = (l: LineNode) => l.name!.startsWith(own);
  const [ours, theirs] = [lines.filter(mine), lines.filter((l) => !mine(l))].map((of) => minOf(of.map(far)));
  return ours <= theirs;
}

/** Where `box` stands clear along its row, at home if it does there and at most `reach` from it otherwise, where `by` allows it. */
function placeInRow(
  box: Box,
  lines: LineNode[],
  texts: Box[],
  size: number,
  canvasW: number,
  reach: number,
  by: (x: number) => boolean,
): number | undefined {
  const apart = size * 0.8;
  const inRow = (o: Box) => box.y < o.y + o.h && box.y + box.h > o.y;
  const clear = (x: number, pad: number) =>
    x >= 0 &&
    x + box.w <= canvasW &&
    !lines.some((l) => lineMeetsBox(l, { ...box, x })) &&
    !texts.some((o) => inRow(o) && x < o.x + o.w + pad && x + box.w + pad > o.x);
  if (clear(box.x, 0)) return box.x;
  const spots = texts.filter(inRow).flatMap((o) => [o.x - apart - box.w - 0.01, o.x + o.w + apart + 0.01]);
  for (const l of lines) {
    // The part of the line inside the name's own height.
    const at = (y: number) => {
      const t = l.y1 === l.y2 ? 0 : Math.min(1, Math.max(0, (y - l.y1) / (l.y2 - l.y1)));
      return l.x1 + (l.x2 - l.x1) * t;
    };
    const [a, b] = [at(box.y), at(box.y + box.h)];
    spots.push(Math.min(a, b) - 3 - box.w, Math.max(a, b) + 3);
  }
  return spots
    .filter((x) => Math.abs(x - box.x) <= reach && clear(x, apart) && by(x))
    .sort((a, b) => Math.abs(a - box.x) - Math.abs(b - box.x))[0];
}

/**
 * A sideways line's name that would land on another line's goes beside it, on the side its own line ends, or else a line
 * higher or lower in the clear air between the rows (`reach` each way), off the bars unless `onBars`. False where there is
 * no such place.
 */
export function stepAsideOfNames(
  name: TextNode,
  nodes: readonly SceneNode[],
  endX: number,
  canvas: { width: number; height: number },
  reach: number,
  onBars: boolean,
): boolean {
  const names = nodes.filter((n): n is TextNode => n.kind === "text" && /^combo-series-label-/.test(n.name ?? ""));
  const box = tightBox(name);
  let x = box.x;
  const met = () =>
    names.map(tightBox).find((o) => x < o.x + o.w && x + box.w > o.x && box.y < o.y + o.h && box.y + box.h > o.y);
  for (let i = 0, o = met(); o && i <= names.length; i++, o = met())
    x = endX < o.x + o.w / 2 ? o.x - 6 - box.w : o.x + o.w + 6;
  if (x >= 0 && x + box.w <= canvas.width && !met()) {
    name.x += x - box.x;
    return true;
  }
  const taken: Box[] = [];
  for (const n of nodes) {
    if (n.kind === "text" && n.text) taken.push(tightBox(n));
    else if (!onBars && n.kind === "rect" && /^(bar|seg)-/.test(n.name ?? "")) taken.push(n);
  }
  const free = (y: number) =>
    y >= 0 &&
    y + box.h <= canvas.height &&
    !taken.some((o) => box.x < o.x + o.w && box.x + box.w > o.x && y < o.y + o.h && y + box.h > o.y);
  const step = box.h + 1;
  for (let d = step; d <= reach; d += step)
    for (const dy of [-d, d])
      if (free(box.y + dy)) {
        name.y += dy;
        return true;
      }
  return false;
}
