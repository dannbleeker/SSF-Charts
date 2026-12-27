/**
 * Where a combo chart's line names stand: beside the line's last point, in the
 * gutter shared with the column names, or spread with them. Split out of
 * `column.ts`; `layoutCombo` is the only caller.
 */
import type { ChartConfig, ChartStyle, Decorations, LayoutAnchors } from "../types";
import { textWidth, type LineNode, type SceneNode, type TextNode } from "../scene";
import { clipToWidth } from "../elements";
import { type Box, MAX_NUDGE_TRAVEL, nearestClearCentre, resolveLabelCollisions, tightBox } from "../collide";
import { footnoteH, nameGutter, titleInkBottom } from "./frame";
import { seriesLabelNodes, type GutterName } from "./column-names";
import { lineMeetsBox, MAX_SEPARATED } from "./line-labels";
import { maxOf, minOf, pushAll } from "../agg";

/**
 * Where a horizontal combo's line name sits relative to the line's last point.
 *
 * Below it by preference, which is where it has always gone — but the floor at
 * 0 was the only bound it had, and `end.y` is wherever that point landed. On a
 * short frame the whole label was therefore drawn past the foot of the chart:
 * y 91.5 with a 14pt box on a 90pt canvas, the same at 300x60 and 200x150, all
 * at the DEFAULT font, and off the chart is onto whatever sits under it on the
 * slide since neither PowerPoint renderer clips.
 *
 * ABOVE the point when below does not fit, rather than clamped into the canvas:
 * clamping was tried first and put the name straight onto the line's own last
 * POINT LABEL on four frames — a trade the frame gate caught, and one nothing
 * downstream can undo now that a point label may not travel more than two em
 * from its mark. Above and below a point are equally true of it, which is the
 * argument `collide.ts` already makes for flipping a point label.
 *
 * The clamp stays as the last resort for a frame too short for either.
 *
 * AIMED AT THE GUTTER BETWEEN ROWS when the row pitch is known, which is the
 * correction 24 and 32pt forced. "Just below the point" is `fs * 0.9` away, and
 * sideways every row carries a category name on the left and a total on the
 * right, both CENTRED on the row — so a name a few points under its point is
 * inside the next row's numbers however small it is shrunk. The clear air is
 * the boundary between two rows, and that is a position rather than a size.
 */
export function horizontalNameY(pointY: number, fs: number, canvasH: number, rowPitch = 0): number {
  const boxH = fs * 1.4;
  // Half a row down lands on the boundary; without a pitch this is the old
  // `fs * 0.9`, so a caller that does not know its rows behaves as before.
  const below = pointY + (rowPitch > 0 ? rowPitch / 2 - boxH / 2 : fs * 0.9);
  if (below >= 0 && below + boxH <= canvasH) return below;
  const above = pointY - (rowPitch > 0 ? rowPitch / 2 + boxH / 2 : fs * 0.9 + boxH);
  if (above >= 0) return above;
  return Math.max(0, Math.min(Math.max(0, below), canvasH - boxH));
}

/**
 * Where an UPRIGHT combo's line name sits relative to the line's last point.
 *
 * Above it by preference, which is where it has always gone — and `end.y` is
 * wherever that point landed, so a line ending near the top of the plot put the
 * name outside the chart: 13pt above a 300x60 frame at 24pt. Below the point
 * when above does not fit, for the reason `horizontalNameY` gives for flipping
 * the other way, and clamped only as the last resort on a frame too short for
 * either.
 */
export function uprightNameY(pointY: number, fs: number, canvasH: number, titleInk = 0): number | null {
  const boxH = fs * 1.4;
  const above = pointY - fs * 1.6;
  // Clear of the TITLE, not merely of the canvas. A line ending near the top of
  // a squeezed plot has the title above it and nothing else, and "on the
  // canvas" put the name across it — the same trade `aboveMarkFontSize` refuses
  // for every value drawn over a mark.
  if (above >= titleInk) return above;
  // Below the point, and never higher than the title's own ink — a point near
  // the top of a squeezed plot is itself inside the title's band, so "just
  // below it" is too.
  const below = Math.max(pointY + fs * 0.2, titleInk);
  if (below + boxH <= canvasH) return below;
  // NEITHER position is available, so there is nowhere to put it. Null rather
  // than the old clamp: the clamp's destination on a frame this short is the
  // title, and a name that reads as part of the chart's title names nothing.
  return null;
}

/**
 * Does the legend already name this series, with something other than the legend
 * in the way of the name at the end of its line? Then the name is said twice and
 * yields — the rule explained where `layoutCombo` calls this.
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
 * Where an upright combo's line name stands when its own spot has text in it:
 * that spot if it is clear, otherwise the nearest clear one UP OR DOWN the
 * gutter within the settle pass's reach, otherwise null (the name is homeless).
 *
 * WHY THE NAME NEEDS A PLACE OF ITS OWN. Where the gutter is merged, one spread
 * lays every name in it out against every other. Where it is not — a secondary
 * axis, a pareto, a 100% base — the name stands just above (or below) its line's
 * last point and knows nothing of what else is in the strip: the column names,
 * the secondary tick numbers, the other lines' names. Naming those lines again
 * (r2-11) put 90 new pairs of text over text into the overlap sweep, three
 * families of them, all one defect:
 *
 *   - a pareto at 300x60/18: "Cumulative %" at 13.5pt just under the title and
 *     0.1pt onto the column name at 5pt, 46 pairs (one per kind the option
 *     rewrites into a combo);
 *   - a pareto at 480x300/18 with long series names: the name hangs 3.6pt under
 *     the point, and the top tick "100" is centred ON the point and reaches
 *     9.2pt below it, 13 pairs;
 *   - ten series on a dual-axis combo, three of them lines ending 3pt apart:
 *     three names above the same few points and seven column names beneath,
 *     31 pairs over five frames.
 *
 * `resolveLabelCollisions` cannot be left to this, which was the first thought.
 * It only moves a label UP, a name already at the top of its strip has the title
 * above it and nothing to climb into, and of two names that collide it moves the
 * upper one — the column name, which had nowhere to go either way.
 *
 * Tick numbers are obstacles first: a spot among them is preferred to a tick
 * given up, because the axis is what makes the line's values readable. Only when
 * no spot clear of the ticks is near enough do they stop being obstacles, and the
 * caller then drops the ones the name stands on — the verdict `gutterExtras`
 * already carries for the merged gutter: a tick that cannot be labelled keeps its
 * gridline and loses its number, and an upright line name has no legend behind it.
 *
 * `limits` bound the name's own extent: the title's ink above (as `uprightNameY`
 * already insists), the foot of the plot below, and — tightened by the caller —
 * the names of the other lines already drawn, so the gutter reads in the order
 * the lines end. The travel allowed is the pass's own (`MAX_NUDGE_TRAVEL`): a
 * placer that may move a name less far than the pass it stands in for loses to it
 * exactly where the strip is crowded — over 3,000 random dual-axis charts a reach
 * of 2 em gave up 499 tick numbers and 142 line names, counted against the scene
 * before this placer existed, where this one gives up 241 and 118.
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
): number | null {
  // The name's node is `fs * 1.4` tall with its text centred in it, so its centre
  // is a fixed distance from its top whatever size the text is drawn at; what is
  // painted is the text's own height, which is smaller when the name was shrunk.
  const toCentre = fs * 0.7;
  const painted = Math.min(fs * 1.4, lf * 1.25);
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
 * The line names an upright combo draws on its own, and the room they share —
 * what `layoutCombo` asks of `uprightNameSlot` and nothing else.
 *
 * `settled` is the strip as the settle pass will leave it, WITHOUT the line
 * names: every other text on the chart, moved by `resolveLabelCollisions` exactly
 * as it will be once the whole scene is built. A name placed in clear air at
 * layout time is only clear if what is around it stays where it was, and the
 * column names do not: when the strip is full the spread pitches them at exactly
 * their own height, the pass reads touching as overlapping, and they climb into
 * whatever room was left above them — measured on a 120x90 dual-axis combo, where
 * seven names rose a step or two each, the top one onto a line name that had been
 * put in the clear air above them. Asking the pass itself is the one answer that cannot
 * disagree with it, and a name clear of THIS strip is left alone by the real
 * pass, by induction: it only ever moves a label up, settles bottom-up, and a
 * label stops at the first step that clears what is settled — a step that
 * already cleared the strip without the name still does.
 *
 * Computed once, from a copy, because the pass moves nodes in place. The point
 * labels are left out because they settle after the names and move around them,
 * never the other way.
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
 * Lay the right-hand gutter out again in one pass, with the line names in it, and
 * say whether it was done.
 *
 * `layoutColumns` has already spread its own names down this strip and emitted
 * them, knowing nothing of the lines. Those nodes are removed and the strip is
 * laid out again with every name in it.
 *
 * AS A FALLBACK (`fallback`: the lines drew their own names and one found no room)
 * the spread is the way out for a strip that has no room to stand a name in, and a
 * strip it cannot lay out either is answered with NOTHING, for every name in it —
 * a verdict that may be taken for a chart nobody can read, and may not be taken
 * for one whose column names are standing and legible just because a line name
 * was homeless. There the spread is not applied: the column names stay as the base
 * laid them and the names the lines drew stay, which is the state this chart was
 * in before its lines were named at all, plus the ones that found room.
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
  // The anchors are there: the lines collected a name only for a base that
  // published them.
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
  /**
   * AND THE SECONDARY STRIP YIELDS AGAIN, because it shares this gutter and
   * its own rule ran too early to see these names.
   *
   * That strip already gives way to whatever was drawn before it — the rule is
   * a few hundred lines up — but it is emitted BEFORE the lines exist, so it
   * could only yield to the column names. Moving the line names into the same
   * strip put fourteen new pairs of tick number on line name: the shape of
   * trade this file has already made twice, a family fixed and a neighbour
   * grown.
   *
   * Same verdict as before. A tick that cannot be labelled inside the chart
   * keeps its gridline and loses its number; a line name upright has no legend
   * behind it and is the only thing naming that series.
   */
  const gutterBoxes = gutter.map((n) => tightBox(n as TextNode));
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
 * A sideways line's name that a line runs through, or that lies on another text (a bar's number, a row's total, a category), goes
 * along its row to the nearest place clear of both, a quarter smaller at most: near its point, or else further along, never nearer
 * to another line than to its own. Where there is
 * none it goes clear of the texts, a line across it or not, at whatever size that takes, and it keeps the smallest size where there
 * is no place at all.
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
 * higher or lower in the clear air between the rows (`reach` each way), off the bars unless `onBars`. False where there is no such place.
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
