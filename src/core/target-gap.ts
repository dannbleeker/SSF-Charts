import { maxOf, minOf } from "./agg";
import { besideBar, pastLines } from "./beside-bar";
import { isLevelLine, overlaps, tightBox, type Box } from "./collide";
import { formatNumber, resolveFormat } from "./format";
import { MIN_LABEL_FS, bandFontSize, cutOf } from "./layout/frame";
import { textWidth, type LineNode, type RectNode, type SceneNode, type TextNode } from "./scene";
import { BoxHash, gridCellRobust } from "./grid";
import type { ChartConfig, ChartStyle, LayoutAnchors, NumberFormat } from "./types";

/** A gap in the format of the bars' own numbers, `bars`. One too small for it is written in its own: a gap that is there is not "0". */
function gapAmount(gap: number, bars: NumberFormat, own: ChartConfig["numberFormat"]): string {
  const none = typeof bars.decimals === "number" && Number(gap.toFixed(bars.decimals)) === 0;
  return formatNumber(gap, { ...(none ? resolveFormat([gap], own) : bars), forceSign: true });
}

/**
 * Budget-vs-actual bridge: on a waterfall, a hatched gap segment shows the
 * distance from the achieved level to the target, with its signed size over or under it.
 */
export function targetGapNodes(
  cfg: ChartConfig,
  style: ChartStyle,
  a: LayoutAnchors,
  c: number,
  t: number,
  valueToPos: (v: number) => number,
  bars: NumberFormat,
): SceneNode[] {
  const H = !!cfg.horizontal;
  const mid = a.categoryX[c];
  const actual = a.columnValue[c];
  const gap = t - actual;
  if (Math.abs(gap) <= 1e-9) return [];
  const v = valueToPos(t);
  const vA = valueToPos(actual);
  const thick = a.categoryWidth[c];
  const lo = Math.min(v, vA);
  const span = Math.abs(vA - v);
  // The hatched gap runs ALONG the value axis and is as thick as the
  // bar, whichever way round that is.
  const box = H ? { x: lo, y: mid - thick / 2, w: span, h: thick } : { x: mid - thick / 2, y: lo, w: thick, h: span };
  const fs = style.fontSize;
  const amount = gapAmount(gap, bars, cfg.numberFormat);
  const pitch = a.categoryX.length > 1 ? a.categoryX[1] - a.categoryX[0] : H ? cfg.height : cfg.width;
  // Sideways the neighbour is a row away, upright a column: each is what bounds the label.
  const size = H ? bandFontSize(fs * 0.95, pitch, 1.5) : fs * 0.95;
  const shrunk = size / (fs * 0.95);
  // Just clear of the bar on the cross axis, centred on the gap along
  // the value axis — the same relationship in both orientations.
  const labelBox = H
    ? { x: lo - 4, y: mid - thick / 2 - fs * 1.5 * shrunk, w: span + 8, h: fs * 1.4 * shrunk }
    : { x: mid - thick / 2 - 4, y: lo - fs * 1.5, w: thick + 8, h: fs * 1.4 };
  const drawn = size > 0 ? gapLabel(amount, size, H ? Infinity : pitch) : null;
  const hatch: SceneNode = {
    kind: "rect",
    ...box,
    fill: style.neutral,
    pattern: "diagonal",
    stroke: style.mutedText,
    strokeWidth: 0.75,
    name: `target-gap-${c}`,
  };
  if (!drawn) return [hatch];
  return [
    hatch,
    {
      kind: "text",
      ...labelBox,
      ...drawn,
      bold: true,
      color: style.text,
      align: "center",
      valign: "bottom",
      name: `target-gap-label-${c}`,
    },
  ];
}

/** "Gap -20" within its own column's `room`: a little smaller, else the number alone, down to the smallest size a label has. */
function gapLabel(amount: string, size: number, room: number): { text: string; fontSize: number } | null {
  for (const [text, floor] of [
    [`Gap ${amount}`, size * 0.75],
    [amount, 0],
  ] as const)
    for (let fontSize = size; fontSize >= Math.max(floor, Math.min(size, MIN_LABEL_FS)); fontSize -= 0.5)
      if (textWidth(text, fontSize, true) <= room - 2) return { text, fontSize };
  return null;
}

/** The room along the value axis. */
type Room = { from: number; to: number };

/** The label of a gap `amount` written past `edge` in the direction of `step`, beyond every line that would run through it; null where the canvas ends first. */
function pastEdge(amount: string, size: number, edge: number, canvas: Room, lines: readonly number[], step: 1 | -1) {
  let at = edge;
  for (;;) {
    const drawn = gapLabel(amount, size, step > 0 ? canvas.to - at : at - canvas.from);
    if (!drawn) return null;
    const w = textWidth(drawn.text, drawn.fontSize, true) + 2;
    const x = step > 0 ? at : at - w;
    const clear = pastLines(x, w, lines, step);
    if (clear === x) return { ...drawn, x, w, align: step > 0 ? ("left" as const) : ("right" as const) };
    at = step > 0 ? clear : clear + w;
  }
}

/** A sideways gap's label stands in its own row, past everything in it: over the bar it would stand on the row above. The gap is the row's first box. */
function besideRow(label: TextNode, row: readonly Box[], canvas: Room, lines: readonly number[]): void {
  const amount = label.text.replace(/^Gap /, "");
  const left = minOf(row.map((b) => b.x)) - 5;
  const right = maxOf(row.map((b) => b.x + b.w)) + 5;
  const after = pastEdge(amount, label.fontSize, right, canvas, lines, 1);
  const before = pastEdge(amount, label.fontSize, left, canvas, lines, -1);
  // On the side the gap is on, where the whole label fits there at its own size, or at all.
  const sides = row[0].x - left < right - row[0].x - row[0].w ? [before, after] : [after, before];
  const whole = sides.filter((l) => l?.text.startsWith("Gap"));
  const drawn = whole.find((l) => l?.fontSize === label.fontSize) ?? whole[0] ?? sides[0] ?? sides[1];
  label.text = drawn?.text ?? "";
  if (!drawn) return;
  label.fontSize = drawn.fontSize;
  label.w = drawn.w;
  label.x = drawn.x;
  label.align = drawn.align;
  label.y = row[0].y + row[0].h / 2 - label.h / 2;
  label.valign = "middle";
}

/** The bars and their numbers of a waterfall, by category. */
export function barsByCategory(nodes: readonly SceneNode[]): Map<number, { bars: RectNode[]; numbers: TextNode[] }> {
  const out = new Map<number, { bars: RectNode[]; numbers: TextNode[] }>();
  for (const n of nodes) {
    const m = /^(?:bar|label)-(\d+)(?:-s\d+)?$/.exec(n.name ?? "");
    if (!m) continue;
    const of = out.get(+m[1]) ?? { bars: [], numbers: [] };
    if (n.kind === "rect") of.bars.push(n);
    else if (n.kind === "text" && n.text) of.numbers.push(n);
    out.set(+m[1], of);
  }
  return out;
}

/** The row or column of a gap: its bars, which way it runs, and what the numbers moved in it keep to. */
interface GapLane {
  gap: RectNode;
  bars: readonly RectNode[];
  horizontal: boolean;
  color: string;
  canvas: Room;
  /** Where the lines that cross the row or column at `ink` stand along the value axis. */
  linesAt: (ink: Box) => number[];
}

/**
 * Each number the gap lies over moves to the part of its bar that is left, or beyond everything in `row`, which it then belongs to.
 * One with no place is given back.
 */
function moveNumbers(numbers: readonly TextNode[], row: Box[], lane: GapLane): TextNode[] {
  const { gap, bars, horizontal } = lane;
  const [at, size] = horizontal ? (["x", "w"] as const) : (["y", "h"] as const);
  const end = (b: Box) => b[at] + b[size];
  const stuck: TextNode[] = [];
  for (const n of numbers) {
    const ink = tightBox(n);
    if (!overlaps(ink, gap)) continue;
    const bar = bars.find((b) => b.name === n.name?.replace("label", "bar"));
    const [before, after] = bar ? [gap[at] - bar[at], end(bar) - end(gap)] : [0, 0];
    const fits = bar && (horizontal || ink.w <= bar.w) && Math.max(before, after) >= ink[size];
    const middle = !bar ? 0 : before > after ? bar[at] + before / 2 : end(bar) - after / 2;
    const half = ink[size] / 2;
    if (bar && fits && pastLines(middle - half, ink[size], lane.linesAt(ink), 1) === middle - half) {
      n[at] += middle - ink[size] / 2 - ink[at];
      continue;
    }
    const ends: [number, number] = [minOf(row.map((b) => b[at])), maxOf(row.map(end))];
    const spot = besideBar(
      ends,
      { ...lane.canvas, lines: lane.linesAt(ink) },
      n.fontSize,
      (f) => (ink[size] * f) / n.fontSize,
    );
    n.color = lane.color;
    if (!spot) {
      stuck.push(n);
      continue;
    }
    n.fontSize = spot.fontSize;
    n[at] += spot.at - tightBox(n)[at];
    row.push(aired(n, horizontal));
  }
  return stuck;
}

/** The box of a number placed in a row. Sideways the next stands on the same line of text, and needs a space. */
function aired(n: TextNode, horizontal: boolean): Box {
  const box = tightBox(n);
  const air = horizontal ? n.fontSize * 0.4 : 0;
  return { ...box, x: box.x - air, w: box.w + 2 * air };
}

/** The gap's own label in the first free place over or under the gap (sideways: beside its row), clear of `numbers`; whether there is one. */
function placeGapLabel(label: TextNode, numbers: readonly TextNode[], lane: GapLane): boolean {
  const { gap, bars, canvas } = lane;
  const ink = tightBox(label);
  if (lane.horizontal) {
    const inRow = { ...ink, y: gap.y + gap.h / 2 - ink.h / 2 };
    besideRow(label, [gap, ...bars, ...numbers.map(tightBox)], canvas, lane.linesAt(inRow));
    return !!label.text;
  }
  const taken = [...bars, ...numbers.map(tightBox)];
  const foot = (b: Box) => b.y + b.h;
  const [from, to] = [Math.min(gap.y, minOf(bars.map((b) => b.y))), Math.max(foot(gap), maxOf(bars.map(foot)))];
  // The last: over the bar's own number, where that had to leave the bar at the top.
  const places = [ink.y, foot(gap) + 2, from - 2 - ink.h, to + 2, minOf(taken.map((b) => b.y)) - 2 - ink.h];
  const crossed = lane.linesAt(ink);
  const struck = (y: number) => pastLines(y, ink.h, crossed, 1) !== y;
  const open = (y: number) =>
    y >= canvas.from && y + ink.h <= canvas.to && !struck(y) && !taken.some((b) => overlaps({ ...ink, y }, b));
  // Then past a line that runs through one of them. On the gap itself only where there is no place off it.
  const past = places.flatMap((y) => ([1, -1] as const).map((s) => pastLines(y, ink.h, crossed, s)));
  const free = [...places, ...past].find((y) => open(y) && !overlaps({ ...ink, y }, gap)) ?? places.find(open);
  if (free != null) label.y += free - ink.y;
  return free != null || !(struck(ink.y) || numbers.some((n) => overlaps(ink, tightBox(n))));
}

/**
 * The hatched gap lies over the bar where the target is short of it, and over the bar's number with it. The number moves out of it,
 * next to its bar, and the gap's own label takes the first place that is left. Where none is, the label goes first, for its size is
 * what a target is drawn for, and the numbers take what it leaves. A number without a place is given back to stand in front of the gap on a plate.
 * Each keeps clear of the numbers placed before it and of `lines`, those that run through its row or column.
 */
export function clearTargetGap(
  gapNodes: readonly SceneNode[],
  { bars, numbers }: { bars: RectNode[]; numbers: TextNode[] },
  horizontal: boolean,
  color: string,
  canvas: Room,
  lines: readonly LineNode[],
  cut?: Room,
): TextNode[] {
  const [gap, label] = gapNodes;
  if (gap?.kind !== "rect") return [];
  // The cut of a broken axis is no place for a number: a line across every few points of it.
  const across = cut ? Array.from({ length: Math.ceil((cut.to - cut.from) / 4) }, (_, i) => cut.from + 4 * i) : [];
  if (cut) across.push(cut.to);
  const linesAt = (ink: Box) => [
    ...across,
    ...lines.flatMap((l) => {
      const [a, b, v] = horizontal ? [l.y1, l.y2, l.x1] : [l.x1, l.x2, l.y1];
      const [lo, len] = horizontal ? [ink.y, ink.h] : [ink.x, ink.w];
      return Math.min(a, b) < lo + len && Math.max(a, b) > lo ? [v] : [];
    }),
  ];
  const lane: GapLane = { gap, bars, horizontal, color, canvas, linesAt };
  // What the place beside the bars is beside of: the numbers that stay as well, and each that is moved there.
  const staying = numbers.filter((n) => !overlaps(tightBox(n), gap));
  const row = (): Box[] => [gap, ...bars, ...staying.map(tightBox)];
  if (label?.kind !== "text") return moveNumbers(numbers, row(), lane);
  const whole = label.text;
  const were = [...numbers, label].map((n) => ({ n, was: { ...n } }));
  const putBack = () => were.forEach(({ n, was }) => Object.assign(n, was));
  const stuck = moveNumbers(numbers, row(), lane);
  if (placeGapLabel(label, numbers, lane)) return stuck;
  putBack();
  // Cut to its number it would stand where the bar's own is looked for.
  if (placeGapLabel(label, staying, lane) && (!horizontal || label.text === whole))
    return moveNumbers(numbers, [...row(), aired(label, horizontal)], lane);
  // With no place at all the hatched gap says it alone: through the bar's number or the zero line it could not be read.
  putBack();
  label.text = "";
  return moveNumbers(numbers, row(), lane);
}

/** What is left of a bar between `from` and `to` beside the places in it that are `taken`, the longest first. */
function partsOf(from: number, to: number, taken: { from: number; to: number }[]): { from: number; room: number }[] {
  const parts: { from: number; room: number }[] = [];
  let at = from;
  for (const t of [...taken].sort((a, b) => a.from - b.from)) {
    parts.push({ from: at, room: Math.min(to, t.from) - at });
    at = Math.max(at, t.to);
  }
  parts.push({ from: at, room: to - at });
  return parts.sort((a, b) => b.room - a.room);
}

/** How many places past its bar's end a number tries, a quarter of its size apart. */
const PAST_STEPS = 17;

/** The lines a number that leaves its bar keeps clear of. */
const crosses = (n: LineNode) => !!n.name?.startsWith("error-") || isLevelLine(n);

/**
 * A number inside its bar that the Target tick runs through goes to the longer part of the bar beside the tick, where it fits
 * there clear of the other numbers. Where neither part holds it, it goes past the end of the bar in `color`, or past the
 * whisker that stands there, where that is clear, on the canvas and with only lines in between: over the rest of its stack or a
 * total it would be read as theirs, so there it stays.
 */
export function clearTargetTicks(
  nodes: readonly SceneNode[],
  horizontal: boolean,
  color: string,
  canvas: { from: number; to: number },
): void {
  const [at, size] = horizontal ? (["x", "w"] as const) : (["y", "h"] as const);
  const bars = new Map<string, RectNode>();
  const ticks = new Map<string, Box>();
  const numbers = new Map<string, { node: TextNode; key: string }[]>();
  for (const n of nodes) {
    const [, kind, series, c] = /^(seg|label|target)-(?:(\d+)-)?(\d+)$/.exec(n.name ?? "") ?? [];
    if (kind === "target" && n.kind === "line") {
      const pad = (n.strokeWidth ?? 1) / 2;
      ticks.set(c, { x: n.x1 - pad, y: n.y1 - pad, w: n.x2 - n.x1 + 2 * pad, h: n.y2 - n.y1 + 2 * pad });
    } else if (kind === "seg" && n.kind === "rect") bars.set(`${series}-${c}`, n);
    else if (kind === "label" && n.kind === "text" && n.text) {
      const of = numbers.get(c) ?? [];
      of.push({ node: n, key: `${series}-${c}` });
      numbers.set(c, of);
    }
  }
  const cut = cutOf(nodes);
  const baseline = nodes.find((n) => n.kind === "line" && n.name === "baseline");
  const zero = baseline?.kind === "line" ? baseline[horizontal ? "x1" : "y1"] : horizontal ? -Infinity : Infinity;
  let around: BoxHash<SceneNode> | undefined;
  const boxOf = (n: SceneNode): Box | undefined =>
    n.kind === "rect" && n.name?.startsWith("seg-")
      ? n
      : n.kind === "text" && n.text
        ? tightBox(n)
        : n.kind === "line" && crosses(n)
          ? { x: Math.min(n.x1, n.x2), y: Math.min(n.y1, n.y2), w: Math.abs(n.x2 - n.x1), h: Math.abs(n.y2 - n.y1) }
          : undefined;
  ticks.forEach((tick, c) => {
    const here = numbers.get(c) ?? [];
    for (const { node, key } of here) {
      const ink = tightBox(node);
      const bar = bars.get(key);
      if (!bar || !overlaps(ink, tick) || ink[at] < bar[at] || ink[at] + ink[size] > bar[at] + bar[size]) continue;
      const parts = partsOf(bar[at], bar[at] + bar[size], [
        { from: tick[at], to: tick[at] + tick[size] },
        ...(cut ? [cut] : []),
      ]);
      const spot = parts
        .filter((p) => p.room >= ink[size])
        .map((p) => p.from + (p.room - ink[size]) / 2)
        .find((v) => !here.some((o) => o.node !== node && overlaps({ ...ink, [at]: v }, tightBox(o.node))));
      if (spot != null) {
        node[at] += spot - ink[at];
        continue;
      }
      if (!around) {
        const things = nodes.flatMap((n) => {
          const box = boxOf(n);
          return box ? [{ n, box }] : [];
        });
        around = new BoxHash(gridCellRobust(things.map((t) => t.box)));
        for (const t of things) around.insert(t.box, t.n);
      }
      const start = Math.min(bar[at], tick[at]) - 2 - ink[size];
      const end = Math.max(bar[at] + bar[size], tick[at] + tick[size]) + 2;
      // Beside the bar, or a little farther out where a whisker or a value line runs there.
      const steps = Array.from({ length: PAST_STEPS }, (_, i) => (i * node.fontSize) / 4);
      const before = steps.map((d) => start - d);
      const after = steps.map((d) => end + d);
      const middle = horizontal ? { y: bar.y + bar.h / 2, h: 1 } : { x: bar.x + bar.w / 2, w: 1 };
      /** Nothing but a line between the bar and there: over the rest of its stack, or a total, it would be read as theirs. */
      const beside = (v: number) => {
        const from = Math.min(v, bar[at] + bar[size] + 1);
        const way: Box = { ...ink, ...middle, [at]: from, [size]: Math.max(v + ink[size], bar[at] - 1) - from };
        return !around!.some(way, (n) => n !== node && n.kind !== "line" && overlaps(way, boxOf(n)!));
      };
      // Past the end its value reaches: on the other side of zero it would be read as a number of the other sign.
      const past = (bar[at] + bar[size] / 2 > zero ? after : before).find((v) => {
        const b = { ...ink, [at]: v };
        if (v < canvas.from || v + ink[size] > canvas.to) return false;
        if (cut && v < cut.to && v + ink[size] > cut.from) return false;
        // A line is only in the way of the digits, not of the air over and under them.
        const digits = { ...b, y: b.y + b.h * 0.2, h: b.h * 0.6 };
        const meets = (n: SceneNode) => n !== node && overlaps(n.kind === "line" ? digits : b, boxOf(n)!);
        return !overlaps(b, tick) && !around!.some(b, meets) && beside(v);
      });
      if (past == null) continue;
      node[at] += past - ink[at];
      node.color = color;
      around.insert(tightBox(node), node);
    }
  });
}
