import { maxOf, minOf } from "./agg";
import { besideBar, type Lane } from "./beside-bar";
import { overlaps, tightBox, type Box } from "./collide";
import { formatNumber, resolveFormat } from "./format";
import { MIN_LABEL_FS, cutOf } from "./layout/frame";
import { textWidth, type RectNode, type SceneNode, type TextNode } from "./scene";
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
  // Just clear of the bar on the cross axis, centred on the gap along
  // the value axis — the same relationship in both orientations.
  const labelBox = H
    ? { x: lo - 4, y: mid - thick / 2 - fs * 1.5, w: span + 8, h: fs * 1.4 }
    : { x: mid - thick / 2 - 4, y: lo - fs * 1.5, w: thick + 8, h: fs * 1.4 };
  const amount = gapAmount(gap, bars, cfg.numberFormat);
  const drawn = gapLabel(
    amount,
    fs * 0.95,
    H ? Infinity : a.categoryX.length > 1 ? a.categoryX[1] - a.categoryX[0] : cfg.width,
  );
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

/** A sideways gap's label stands in its own row, past everything in it: over the bar it would stand on the row above. The gap is the row's first box. */
function besideRow(label: TextNode, row: readonly Box[], canvas: { from: number; to: number }): void {
  const amount = label.text.replace(/^Gap /, "");
  const left = minOf(row.map((b) => b.x)) - 5;
  const right = maxOf(row.map((b) => b.x + b.w)) + 5;
  const [after, before] = [canvas.to - right, left - canvas.from].map((room) => gapLabel(amount, label.fontSize, room));
  // On the side the gap is on, where the whole label fits there at its own size, or at all.
  const sides = row[0].x - left < right - row[0].x - row[0].w ? [before, after] : [after, before];
  const whole = sides.filter((l) => l?.text.startsWith("Gap"));
  const drawn = whole.find((l) => l?.fontSize === label.fontSize) ?? whole[0] ?? sides[0] ?? sides[1];
  label.text = drawn?.text ?? "";
  if (!drawn) return;
  label.fontSize = drawn.fontSize;
  label.w = textWidth(drawn.text, drawn.fontSize, true) + 2;
  label.x = drawn === after ? right : left - label.w;
  label.align = drawn === after ? "left" : "right";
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

/**
 * The hatched gap lies over the bar where the target is short of it, and over the bar's number with it. The number moves to
 * the part of its bar that is left, or beyond the gap where none is, and where the row or column is full it is given back to stand in
 * front of the gap on a plate; then the gap's own label takes the first place over or
 * under the gap that is free, on the canvas and not on the bar (sideways: beside its row).
 */
export function clearTargetGap(
  gapNodes: readonly SceneNode[],
  { bars, numbers }: { bars: RectNode[]; numbers: TextNode[] },
  horizontal: boolean,
  color: string,
  canvas: Lane,
): TextNode[] {
  const [gap, label] = gapNodes;
  const front: TextNode[] = [];
  if (gap?.kind !== "rect") return front;
  const [at, size] = horizontal ? (["x", "w"] as const) : (["y", "h"] as const);
  const end = (b: Box) => b[at] + b[size];
  const from = Math.min(gap[at], minOf(bars.map((b) => b[at])));
  const to = Math.max(end(gap), maxOf(bars.map(end)));
  for (const n of numbers) {
    const ink = tightBox(n);
    if (!overlaps(ink, gap)) continue;
    const bar = bars.find((b) => b.name === n.name?.replace("label", "bar"));
    const [before, after] = bar ? [gap[at] - bar[at], end(bar) - end(gap)] : [0, 0];
    const fits = bar && (horizontal || ink.w <= bar.w) && Math.max(before, after) >= ink[size];
    if (bar && fits) {
      const middle = before > after ? bar[at] + before / 2 : end(bar) - after / 2;
      n[at] += middle - ink[size] / 2 - ink[at];
    } else {
      const spot = besideBar([from, to], canvas, n.fontSize, (f) => (ink[size] * f) / n.fontSize);
      n.color = color;
      if (spot) {
        n.fontSize = spot.fontSize;
        n[at] += spot.at - tightBox(n)[at];
      } else front.push(n);
    }
  }
  if (label?.kind !== "text") return front;
  const ink = tightBox(label);
  if (horizontal) {
    besideRow(label, [gap, ...bars, ...numbers.map(tightBox)], canvas);
    return front;
  }
  const taken = [...bars, ...numbers.map(tightBox)];
  // The last: over the bar's own number, where that had to leave the bar at the top.
  const places = [ink.y, end(gap) + 2, from - 2 - ink.h, to + 2, minOf(taken.map((b) => b.y)) - 2 - ink.h];
  const free = places.find(
    (y) => y >= canvas.from && y + ink.h <= canvas.to && !taken.some((b) => overlaps({ ...ink, y }, b)),
  );
  if (free != null) label.y += free - ink.y;
  // With no place at all the hatched gap says it alone: through the bar's number neither could be read.
  else if (numbers.some((n) => overlaps(ink, tightBox(n)))) label.text = "";
  return front;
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
const CROSSES = /^(error|value-line)-/;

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
  let around: BoxHash<SceneNode> | undefined;
  const boxOf = (n: SceneNode): Box | undefined =>
    n.kind === "rect" && n.name?.startsWith("seg-")
      ? n
      : n.kind === "text" && n.text
        ? tightBox(n)
        : n.kind === "line" && CROSSES.test(n.name ?? "")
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
      const past = (horizontal ? [...after, ...before] : [...before, ...after]).find((v) => {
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
