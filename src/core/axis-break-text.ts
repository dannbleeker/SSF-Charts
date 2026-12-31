import { maxOf, minOf } from "./agg";
import { isLevelLine, overlaps, tightBox, VALUE_NUMBER, type Box } from "./collide";
import { BREAK_SKEW } from "./layout/frame";
import type { LineNode, RectNode, SceneNode, TextNode } from "./scene";

/** The digits of a text, without the air of its line. */
const inkOf = (t: TextNode): Box => {
  const box = tightBox(t);
  return { ...box, y: box.y + box.h * 0.18, h: box.h * 0.68 };
};

type Anchor = { reads: (at: Box, loosely: boolean) => boolean; beside: number[] };

/** Whether the box `at` is on the far side of the cut from what it names, which stands from `top` to `bottom` wholly on one side. */
const acrossCut = (at: Box, top: number, bottom: number, lines: number[]): boolean =>
  (top > lines[1] && at.y + at.h <= lines[0]) || (bottom < lines[0] && at.y >= lines[1]);

/**
 * Whether a number moved to the box `at` still reads as its own: a bar's stands on the bar's side of the cut, and a combo line's beside
 * its point (`staysWithItsPoint`). `loosely` a bar's number is not asked for that side, nor a point's for the distance: the ways out of a number that is cut through.
 * Then a point's number may cross the cut too, but not into a bar, whose value it would read as.
 * `beside` is where it stands closest.
 */
function staysWithItsMark(t: TextNode, nodes: readonly SceneNode[], lines: number[]): Anchor {
  const [, li, c] = /^combo-label-(\d+)-(\d+)$/.exec(t.name ?? "") ?? [];
  if (li) return staysWithItsPoint(t, li, c, nodes, lines);
  // `label-1-0` names `seg-1-0`, and a total names every bar of its column.
  const of = (t.name ?? "").replace(/^\D+/, "-");
  const bars = nodes.filter(
    (n): n is RectNode => n.kind === "rect" && /^(?:seg|bar)-/.test(n.name ?? "") && n.name!.endsWith(of) && n.h > 0,
  );
  if (!bars.length) return { reads: () => true, beside: [] };
  const top = minOf(bars.map((n) => n.y));
  const bottom = maxOf(bars.map((n) => n.y + n.h));
  return { reads: (at, loosely) => loosely || !acrossCut(at, top, bottom, lines), beside: [] };
}

/** For the number of a combo line's point: on its side of the cut, close to its marker, and no closer to another line's in the column. */
function staysWithItsPoint(t: TextNode, li: string, c: string, nodes: readonly SceneNode[], lines: number[]): Anchor {
  const marks = nodes.filter((n) => n.kind === "rect" && /^combo-marker-\d+-/.test(n.name ?? "")) as RectNode[];
  const middle = (m: RectNode) => m.y + m.h / 2;
  const own = marks.find((m) => m.name === `combo-marker-${li}-${c}`);
  if (!own) return { reads: () => false, beside: [] };
  const others = marks.filter((m) => m !== own && m.name?.endsWith(`-${c}`));
  const away = (at: Box, y: number) => Math.max(at.y - y, y - at.y - at.h, 0);
  const y = middle(own);
  const clearOfBars = (at: Box) => !nodes.some((n) => isBar(n) && n.kind === "rect" && overlaps(at, n));
  const h = inkOf(t).h;
  const reads = (at: Box, loosely: boolean) => {
    const gap = away(at, y);
    return (
      (loosely
        ? !acrossCut(at, y, y, lines) || clearOfBars(at)
        : gap <= t.fontSize * 1.5 && !acrossCut(at, y, y, lines)) && others.every((m) => away(at, middle(m)) >= gap)
    );
  };
  return { reads, beside: [own.y - h - 1.5, own.y + own.h + 1.5] };
}

/** A piece of a combo's line, as the box of what it passes at the columns `ink` covers: the whole line's box would be mostly air. */
function lineBy(n: LineNode, ink: Box): Box | undefined {
  const x0 = Math.max(Math.min(n.x1, n.x2), ink.x);
  const x1 = Math.min(Math.max(n.x1, n.x2), ink.x + ink.w);
  if (x0 >= x1) return undefined;
  const at = (x: number) => n.y1 + ((n.y2 - n.y1) * (x - n.x1)) / (n.x2 - n.x1);
  return { x: x0, y: Math.min(at(x0), at(x1)), w: x1 - x0, h: Math.abs(at(x1) - at(x0)) };
}

/** The bars, which the band of the cut hides. A combo's lines and markers are drawn over the band. */
const isBar = (n: SceneNode): boolean => n.kind === "rect" && /^(?:seg|bar)-/.test(n.name ?? "");

/** The box of a node a number has to keep off: another text, a bar, a marker, or a line that crosses it. */
function boxOf(n: SceneNode): Box | undefined {
  // A value line's number gives way to the others when it is settled (`settleValueLineLabels`).
  if (n.kind === "text") return n.text && !/^value-line-label-/.test(n.name ?? "") ? inkOf(n) : undefined;
  if (n.kind === "rect") return /^(?:seg|bar|target-gap|combo-marker)-/.test(n.name ?? "") ? n : undefined;
  if (n.kind !== "line" || !/^(?:error|target|value-line|combo-line)-/.test(n.name ?? "")) return undefined;
  return { x: Math.min(n.x1, n.x2), y: Math.min(n.y1, n.y2), w: Math.abs(n.x2 - n.x1), h: Math.abs(n.y2 - n.y1) };
}

/**
 * The last word on a broken axis. The layout keeps its columns' numbers off the lines of the cut, and then a whisker, a target or a
 * neighbour moves some of them, and a combo's lines bring their own, none of which knows of the cut. A number that ended on one of its lines, or on a value line by it, goes to the nearest
 * free place over the cut or a value line, under one of them, or in the middle of the cut; one written on its bar stays on that bar, and so out of the
 * middle, and each stays on its mark's side of the cut, a line's number by its point, while it can. With no such place it stays.
 */
export function clearNumbersOfCut(nodes: readonly SceneNode[], top: number, bottom: number): void {
  const band = nodes.find((n) => n.name === "axis-break");
  if (band?.kind !== "rect") return;
  const lines = [band.y, band.y + band.h];
  const strikes = (b: Box) => lines.some((y) => b.y < y + BREAK_SKEW && b.y + b.h > y - BREAK_SKEW);
  // Close to the cut its lines are what kept a number under a value line (`clearTotalsOfLevelLines`), so both are answered here.
  const levels = nodes.filter(isLevelLine);
  const levelsBy = (b: Box) => levels.filter((l) => l.x1 < b.x + b.w && l.x2 > b.x).map((l) => l.y1);
  const clearOfLevels = (b: Box, air = 1) => levelsBy(b).every((y) => y <= b.y - air || y >= b.y + b.h + air);
  // Nor may one move onto the zero line. One inside a bar that crosses it stands there by the layout's own choice.
  const zero = nodes.find((n): n is LineNode => n.kind === "line" && n.name === "baseline")?.y1 ?? NaN;
  const onZero = (b: Box) => b.y < zero && b.y + b.h > zero;
  const numbers = nodes.filter((n): n is TextNode => n.kind === "text" && !!n.text && VALUE_NUMBER.test(n.name ?? ""));
  const atCut = (b: Box) => b.y < lines[1] + 2 * b.h && b.y + b.h > lines[0] - 2 * b.h;
  const struck = numbers.filter((t) => {
    const ink = inkOf(t);
    return strikes(ink) || (!clearOfLevels(ink) && atCut(ink));
  });
  if (!struck.length) return;
  const reach = 3 * maxOf(struck.map((t) => inkOf(t).h)) + BREAK_SKEW;
  const near = nodes.flatMap((n) => {
    const box = boxOf(n);
    return box && box.y < lines[1] + reach && box.y + box.h > lines[0] - reach ? [{ n, box }] : [];
  });
  for (const t of struck) {
    const ink = inkOf(t);
    // A total is no bar's own number, though the cut may leave it standing on one. A point's number stands at its line.
    const total = /^total-/.test(t.name ?? "");
    const ofPoint = /^combo-/.test(t.name ?? "");
    // The marker it stands by is no more in its way than its line is.
    const ownMarker = ofPoint ? t.name?.replace("label", "marker") : undefined;
    const beside = near.flatMap(({ n, box: was }) => {
      // A number before this one may have moved.
      const all = n.kind === "text" ? inkOf(n) : was;
      if (n === t || n.name === ownMarker || all.x >= ink.x + ink.w || all.x + all.w <= ink.x) return [];
      const line = n.kind === "line" && /^combo-line-/.test(n.name ?? "") ? n : undefined;
      const box = line ? !ofPoint && lineBy(line, ink) : all;
      return box ? [{ n, box }] : [];
    });
    const own = beside.find(({ n, box }) => !total && isBar(n) && ink.y >= box.y && ink.y + ink.h <= box.y + box.h);
    const point = staysWithItsMark(t, nodes, lines);
    const places = [
      lines[0] - BREAK_SKEW - ink.h - 0.5,
      lines[1] + BREAK_SKEW + 0.5,
      (lines[0] + lines[1] - ink.h) / 2,
      ...point.beside,
      ...levelsBy(ink).flatMap((y) => [y - ink.h - 1.5, y + 1.5]),
    ]
      // `near` holds what stands within reach of the cut.
      .filter((y) => y + ink.h > lines[0] - reach && y < lines[1] + reach)
      .sort((a, b) => Math.abs(a - ink.y) - Math.abs(b - ink.y));
    // A line's number that so much as touches another text is left out later (`unplaceableComboLabels`).
    const whole = ofPoint && tightBox(t);
    const hits = ({ n, box }: { n: SceneNode; box: Box }, y: number) => {
      if (n.kind === "text" && whole) return overlaps({ ...whole, y: whole.y + y - ink.y }, tightBox(n));
      // The band of the cut hides the bar behind it, and a total may stand on it.
      const hidden = total && isBar(n) && y >= lines[0] && y + ink.h <= lines[1];
      return !hidden && overlaps({ ...ink, y }, box);
    };
    /** A combo's line through a point's number at `y`, or its own marker under it: it reads no better there than on the cut's line. */
    const crossed = (y: number) =>
      ofPoint &&
      near.some(({ n, box }) => {
        if (n.name === ownMarker) return overlaps({ ...ink, y }, box);
        if (n.kind !== "line" || !/^combo-line-/.test(n.name ?? "")) return false;
        const passes = lineBy(n, { ...ink, y });
        return !!passes && overlaps({ ...ink, y }, passes);
      });
    const freeAt = (loosely: boolean, air = 1, offLines = false) =>
      places.find((y) => {
        const at = { ...ink, y };
        if (strikes(at) || onZero(at) || !clearOfLevels(at, air) || y < top || y + ink.h > bottom) return false;
        // A nudge off the line that grazes it leaves a number where it was read before.
        const nudge = Math.abs(y - ink.y) <= ink.h;
        if (!nudge && !point.reads(at, loosely)) return false;
        if (own && y + ink.h > lines[0] && y < lines[1]) return false;
        if (own && (y < own.box.y || y + ink.h > own.box.y + own.box.h)) return false;
        return !(offLines && crossed(y)) && !beside.some((b) => b.n !== own?.n && hits(b, y));
      });
    // Where it stands a line of the cut may only graze it, which is better than far from its mark.
    // The lines of the cut climb from the left to the right, by `BREAK_SKEW` about their middle.
    const climb = BREAK_SKEW * (1 - (2 * (ink.x + ink.w / 2 - band.x)) / band.w);
    const cutHere = lines.map((y) => y + climb);
    const readable = clearOfLevels(ink, 0) && cutHere.every((y) => y < ink.y + ink.h * 0.2 || y > ink.y + ink.h * 0.8);
    const stays = readable && !beside.some((b) => b.n.kind === "text" && hits(b, ink.y));
    const free =
      freeAt(false, 1, true) ??
      (ofPoint ? freeAt(true, 1, true) : undefined) ??
      freeAt(false) ??
      (stays ? undefined : (freeAt(false, 0) ?? freeAt(true)));
    if (free != null) t.y += free - ink.y;
  }
}
