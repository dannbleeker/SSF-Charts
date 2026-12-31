import type { LineNode, RectNode, SceneNode, TextNode } from "./scene";
import { plateFill } from "./color";
import { BoxHash, gridCellRobust } from "./grid";
import { bringToFront, dataMarks, inkBox, paint, type Mark } from "./band-labels";
import { cutOf } from "./layout/frame";
import { overlaps, segmentHitsBox, tightBox, type Box, COLUMN_TOTAL } from "./collide";

/** The air kept between a value line's number and the column or text beside it, in points. */
const AIR = 2;

/** The places along a line tried for one number, capped so a chart of thousands of columns does not make each number read them all. */
const MAX_PLACES = 200;
/** Fewer each when there are more lines than a person draws. */
const placesFor = (labels: number) => (labels > 20 ? 4 : MAX_PLACES);

/**
 * The total at the line's left end that the line strikes because the line's own number stands where the total would step to
 * (`clearTotalsOfLevelLines` keeps them apart), and the place just over the line it takes once that number is gone.
 */
function totalUnderLine(
  totals: TextNode[],
  label: TextNode,
  line: LineNode,
  blocked: (b: Box, own: TextNode) => boolean,
) {
  const number = tightBox(label);
  for (const t of totals) {
    const box = tightBox(t);
    if (!(line.y1 > box.y && line.y1 < box.y + box.h)) continue;
    const to = { ...box, y: line.y1 - 2 - box.h };
    // The 0.6 em of air `clearTotalsOfLevelLines` keeps beside a total.
    const air = { ...to, x: to.x - t.fontSize * 0.6, w: to.w + t.fontSize * 1.2 };
    if (overlaps(air, number) && to.y >= 0 && !blocked(air, t)) return { node: t, dy: to.y - box.y, air };
  }
  return undefined;
}

/**
 * Where decor `valueLineNodes` put a number that `resolveLabelCollisions` has since carried more than its own height off its
 * line's side to clear a text there (the first column's total): that home y, or undefined if it has not strayed.
 */
function homeOf(label: TextNode, line: LineNode | undefined): number | undefined {
  if (!line || label.valign === "middle") return undefined;
  const fs = label.fontSize / 0.95;
  const home = label.valign === "top" ? line.y1 + fs * 0.1 : line.y1 - fs * 1.5;
  return home - label.y > label.fontSize ? home : undefined;
}

/** The height of a level axis line. */
function axisAt(nodes: SceneNode[]): number | undefined {
  const base = nodes.find((n) => n.name === "baseline");
  return base?.kind === "line" && base.y1 === base.y2 ? base.y1 : undefined;
}

/**
 * Where a number beside its line keeps off the two lines of a cut axis: where it is, else over or under its line, else in the
 * middle of the cut, over it or under it. The cut runs the whole way across, so no place along the line would do, and so does the axis under it (`axis`),
 * which it keeps off too where one of those places does.
 */
function offCut(
  label: TextNode,
  line: LineNode | undefined,
  cut: { from: number; to: number } | undefined,
  axis: number | undefined,
): number {
  if (!cut || !line) return label.y;
  const at = tightBox(label);
  const inCut = (cut.from + cut.to - at.h) / 2;
  const clear = (y: number) =>
    y >= 0 &&
    (y + at.h * 0.85 <= cut.from || y + at.h * 0.15 >= cut.to || (y === inCut && at.h * 0.7 <= cut.to - cut.from)) &&
    (y + at.h * 0.85 <= line.y1 || y + at.h * 0.15 >= line.y1);
  const offAxis = (y: number) => clear(y) && (axis === undefined || y + at.h * 0.85 <= axis || y + at.h * 0.15 >= axis);
  if (offAxis(at.y)) return label.y;
  const places = [line.y1 - at.h - 1, line.y1 + 1, inCut, cut.from - at.h, cut.to].filter(clear);
  const off = places.filter(offAxis);
  const near = off.length || clear(at.y) ? off : places;
  if (!near.length) return label.y;
  near.sort((a, b) => Math.abs(a - at.y) - Math.abs(b - at.y));
  return label.y + near[0] - at.y;
}

/** The plate a number stands on over what its line crosses, or none where the line has no room for it. */
function plateUnder(label: TextNode, ink: Box, row: Box, background: unknown): RectNode | undefined {
  // Never past the line's own ends: on a narrow chart the number is wider than the plot, and a plate must not leave the frame.
  const left = Math.max(ink.x - AIR, row.x);
  const right = Math.min(ink.x + ink.w + AIR, row.x + row.w);
  if (right <= left) return undefined;
  return {
    kind: "rect",
    x: left,
    y: ink.y,
    w: right - left,
    h: ink.h,
    fill: plateFill(background),
    name: label.name!.replace("-label", "-plate"),
  };
}

/** A number kept where it was carried: an arrow or a tail through it there is broken by its plate. */
function plateWhereStruck(label: TextNode, strokes: LineNode[], row: Box, background: unknown): RectNode | undefined {
  const at = inkBox(label);
  const through = strokes.some((l) => segmentHitsBox(l.x1, l.y1, l.x2, l.y2, at));
  return through ? plateUnder(label, at, row, background) : undefined;
}

/**
 * Settles each value line's number. It starts at the left end of its line unless a shape under it (the first column, a
 * waterfall's grey total) would make it unreadable; then it takes the first place along its line, from the left, clear of
 * the columns and other text, or else stays and gets a plate in the chart's background, as in `settleBandLabels`.
 * It leaves the place of the first column's total (`totalUnderLine`) the same way, if there is another.
 *
 * A number carried off its line (`homeOf`) comes back and takes a place as above, or one clear of other text on a plate
 * over a column.
 *
 * A line with others close over AND under it keeps its number ON it, mid-height (decor `valueLineNodes`), since beside it
 * it would read as another line's. It takes a place along the line clear of other text and numbers, and breaks the line
 * with its plate.
 *
 * Mutates positions in place, and puts a plated number and its plate last in `nodes`.
 */
export function settleValueLineLabels(nodes: SceneNode[], background: unknown): void {
  const labels = nodes.filter(
    (n): n is TextNode => n.kind === "text" && !!n.text && /^value-line-label-\d+$/.test(n.name ?? ""),
  );
  if (!labels.length) return;
  const lines = new Map<string, LineNode>();
  for (const n of nodes) if (n.kind === "line" && /^value-line-\d+$/.test(n.name ?? "")) lines.set(n.name!, n);
  // The value lines themselves are not what hides a number: it stands on them by design. Nor is the cut of the axis, which
  // `offCut` answers for: it is the background, and a plate over it would wipe out a piece of its lines.
  const marks = dataMarks(nodes.filter((n) => !/^(?:value-line-\d+$|axis-break)/.test(n.name ?? "")));
  const covering = new BoxHash<Mark>(gridCellRobust(marks.map((m) => m.box)));
  for (const m of marks) covering.insert(m.box, m);
  const own = new Set<SceneNode>(labels);
  const texts = nodes.filter((n): n is TextNode => n.kind === "text" && !!n.text && !own.has(n));
  const standing = new BoxHash<Box>(gridCellRobust(texts.map(tightBox)));
  for (const t of texts) standing.insert(tightBox(t), tightBox(t));

  const lineOf = (l: TextNode) => lines.get(l.name!.replace("-label", ""));
  const onItsLine = labels.filter((l) => l.valign === "middle");
  const strayed = new Map(labels.flatMap((l) => (homeOf(l, lineOf(l)) === undefined ? [] : [[l, l.y] as const])));
  const strokes = nodes.filter(
    (n): n is LineNode => n.kind === "line" && /^(?:cagr-line|diff-|callout-tail-)/.test(n.name ?? ""),
  );
  const struck = (b: Box) => {
    const ink = paint(b);
    // A stroke along the number's foot or over its head does not go through its digits.
    const digits = { ...b, y: b.y + b.h * 0.2, h: b.h * 0.6 };
    return (
      covering.some(ink, (m) => overlaps(ink, m.box) && m.hits(ink)) ||
      strokes.some((l) => segmentHitsBox(l.x1, l.y1, l.x2, l.y2, digits))
    );
  };
  const cut = cutOf(nodes);
  const axis = axisAt(nodes);
  const totals = texts.filter((t) => COLUMN_TOTAL.test(t.name ?? ""));
  const most = placesFor(labels.length);
  const plated: { label: TextNode; plate: RectNode }[] = [];
  const inPlace = labels.filter((l) => l.valign !== "middle" && !strayed.has(l));
  // The lowest first, as `resolveLabelCollisions` carried them: one that finds no place goes back up, and the next must see it there.
  const back = [...strayed.keys()].sort((a, b) => b.y - a.y);
  for (const label of [...inPlace, ...back, ...onItsLine]) {
    const line = lineOf(label);
    const wasAt = strayed.get(label);
    label.y = homeOf(label, line) ?? label.y;
    label.y = offCut(label, line, cut, axis);
    const onLine = label.valign === "middle" && !!line;
    if (onLine) label.y = line.y1 - label.h / 2;
    const ink = inkBox(label);
    // Another value line through it runs the whole way across, so no place along the line is clear of it: a plate.
    const crossed = [...lines.values()].some((l) => l !== line && l.y1 > ink.y + 1 && l.y1 < ink.y + ink.h - 1);
    // Every number is there for the next: `offCut` and a way back can put two of them at one height.
    const settle = () => standing.insert(tightBox(label), tightBox(label));
    const total =
      line && !onLine && !crossed
        ? totalUnderLine(totals, label, line, (b, own) => {
            const at = tightBox(own);
            const other = (o: Box) => overlaps(b, o) && !(o.x === at.x && o.y === at.y);
            // Off the lines of a cut axis too, which is where `clearNumbersOfCut` may just have taken it from.
            const onCut = !!cut && b.y + b.h * 0.85 > cut.from && b.y + b.h * 0.15 < cut.to;
            return onCut || struck(b) || standing.some(b, other);
          })
        : undefined;
    // Room to tell it from the number beside it: "Ø 113" and "90" are not to read "Ø 11390", nor "600" and "Ø 592" as one line.
    // Where that finds no place, a number that has not left its line stands as close as `AIR`.
    let beside = label.fontSize * 0.6;
    const onText = (b: Box) => {
      const air = { ...b, x: b.x - beside, w: b.w + 2 * beside };
      return standing.some(air, (o) => overlaps(air, o)) || (!!total && overlaps(b, total.air));
    };
    const standsWell = () => !onLine && !crossed && !total && !struck(ink) && !onText(ink);
    if (standsWell()) {
      settle();
      continue;
    }
    // Each place a column or text ends is where a gap begins.
    const row = { x: line?.x1 ?? ink.x, y: ink.y, w: (line?.x2 ?? ink.x) - (line?.x1 ?? ink.x), h: ink.h };
    const starts: number[] = onLine ? [ink.x] : [];
    const end = (b: Box, air = AIR) => {
      if (overlaps(row, b)) starts.push(b.x + b.w + air);
      return false;
    };
    covering.some(paint(row), (m) => end(m.box));
    standing.some(row, (b) => end(b, Math.max(AIR, beside + 0.01)));
    if (wasAt === undefined) standing.some(row, (b) => end(b));
    if (total) starts.push(total.air.x + total.air.w);
    // And past each arrow or callout's tail that crosses the row.
    for (const l of strokes) if (segmentHitsBox(l.x1, l.y1, l.x2, l.y2, row)) starts.push(Math.max(l.x1, l.x2) + AIR);
    const taken = (b: Box) => struck(b) || onText(b);
    const mayCover = onLine || wasAt !== undefined;
    // With another line through it all along, only a text or number under it is a reason to move.
    const places = (crossed && !mayCover && !onText(ink) ? [] : starts).sort((p, q) => p - q).slice(0, most);
    const clear = (hit: (b: Box) => boolean) =>
      places.find((s) => s >= ink.x && s + ink.w <= row.x + row.w && !hit({ ...ink, x: s }));
    // On its own line, back at it or in a text's place with no better one, it may cover a column, never another text.
    let x = clear(taken);
    if (x === undefined && wasAt === undefined) {
      beside = 0;
      if (standsWell()) {
        settle();
        continue;
      }
      x = clear(taken);
    }
    x ??= mayCover || crossed || onText(ink) ? clear(onText) : undefined;
    if (x === undefined && wasAt !== undefined) {
      label.y = wasAt;
      settle();
      const plate = plateWhereStruck(label, strokes, row, background);
      if (plate) plated.push({ label, plate });
      continue;
    }
    if (x !== undefined) {
      label.x = x;
      label.w = ink.w + 4;
      ink.x = x;
      if (total) {
        total.node.y += total.dy;
        standing.insert(tightBox(total.node), tightBox(total.node));
      }
    }
    settle();
    if (!onLine && !crossed && !struck(ink)) continue;
    const plate = plateUnder(label, ink, row, background);
    if (plate) plated.push({ label, plate });
  }
  if (plated.length) bringToFront(nodes, plated);
  dropNumbersUnder(nodes, labels);
}

/** A combo line's number that a value line's number could not get away from goes: two printed on each other read as neither. */
function dropNumbersUnder(nodes: SceneNode[], labels: readonly TextNode[]): void {
  const taken = labels.map(tightBox);
  const under = (n: SceneNode) =>
    n.kind === "text" && /^combo-label-/.test(n.name ?? "") && taken.some((b) => overlaps(b, tightBox(n)));
  for (let i = nodes.length - 1; i >= 0; i--) if (under(nodes[i])) nodes.splice(i, 1);
}
