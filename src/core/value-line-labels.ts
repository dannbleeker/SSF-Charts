import type { LineNode, RectNode, SceneNode, TextNode } from "./scene";
import { flatOver, layoutBackground } from "./color";
import { BoxHash, gridCellRobust } from "./grid";
import { bringToFront, dataMarks, inkBox, paint, type Mark } from "./band-labels";
import { overlaps, segmentHitsBox, tightBox, type Box } from "./collide";

/** The air kept between a value line's number and the column or text beside it, in points. */
const AIR = 2;

/** The places along a line tried for one number: a chart of thousands of columns must not make each number read them all. */
const MAX_PLACES = 200;
/** And with more lines than a person draws, fewer each: 256 lines over 4,096 columns took five seconds. */
const placesFor = (labels: number) => (labels > 20 ? 4 : MAX_PLACES);

/**
 * The total at the left end that its line strikes because the line's own number stands where the total would step to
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
    // As much air as that pass keeps.
    const air = { ...to, x: to.x - t.fontSize * 0.6, w: to.w + t.fontSize * 1.2 };
    if (overlaps(air, number) && to.y >= 0 && !blocked(air, t)) return { node: t, dy: to.y - box.y, air };
  }
  return undefined;
}

/**
 * Where decor `valueLineNodes` put a number that `resolveLabelCollisions` has since carried more than its own height up its
 * line's side, off a text there (the first column's total): so far off it reads as another line's, or as nobody's.
 */
function homeOf(label: TextNode, line: LineNode | undefined): number | undefined {
  if (!line || label.valign === "middle") return undefined;
  const fs = label.fontSize / 0.95;
  const home = label.valign === "top" ? line.y1 + fs * 0.1 : line.y1 - fs * 1.5;
  return home - label.y > label.fontSize ? home : undefined;
}

/**
 * A value line's number stands at the left end of its line, where the first column can stand under it: "1,500" half on
 * white and half on the grey of a waterfall's first total, which is unreadable. It stays where no shape is under it.
 * Else it takes the first place along its line, from the left, that holds it clear of the columns and the other text: the
 * gap between two columns, or past the last. Else it stays and a plate in the chart's background goes under it, as under a
 * band's name over a 100% stack (`settleBandLabels`).
 *
 * Where the total of the first column wants its place (`totalUnderLine`), it leaves it in the same way, if there is another.
 *
 * A number that was carried off its line (`homeOf`) comes back to it, and takes a place along it as above, or one clear of the
 * other text on a plate over a column.
 *
 * A line with others close over AND under it has its number ON it, in the middle of its height (decor `valueLineNodes`):
 * beside it, it would stand against another line and read as that one's. It keeps that height whatever the passes between
 * did to it, takes a place along the line clear of the other text and numbers, and breaks the line with its plate.
 *
 * Mutates a moved number's position in place, and puts a plated one and its plate last in `nodes`.
 */
export function settleValueLineLabels(nodes: SceneNode[], background: unknown): void {
  const labels = nodes.filter(
    (n): n is TextNode => n.kind === "text" && !!n.text && /^value-line-label-\d+$/.test(n.name ?? ""),
  );
  if (!labels.length) return;
  const lines = new Map<string, LineNode>();
  for (const n of nodes) if (n.kind === "line" && /^value-line-\d+$/.test(n.name ?? "")) lines.set(n.name!, n);
  // The value lines themselves are not what hides a number: it stands on them by design.
  const marks = dataMarks(nodes.filter((n) => !lines.has(n.name ?? "")));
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
  const totals = texts.filter((t) => /^total-\d+$/.test(t.name ?? ""));
  const most = placesFor(labels.length);
  const plated: { label: TextNode; plate: RectNode }[] = [];
  const inPlace = labels.filter((l) => l.valign !== "middle" && !strayed.has(l));
  // The lowest first, as that pass carried them: one that finds no place goes back up, and the next must see it there.
  const back = [...strayed.keys()].sort((a, b) => b.y - a.y);
  for (const label of [...inPlace, ...back, ...onItsLine]) {
    const line = lineOf(label);
    const wasAt = strayed.get(label);
    label.y = homeOf(label, line) ?? label.y;
    const onLine = label.valign === "middle" && !!line;
    if (onLine) label.y = line.y1 - label.h / 2;
    const ink = inkBox(label);
    // Another value line through it runs the whole way across, so no place along the line is clear of it: a plate.
    const crossed = [...lines.values()].some((l) => l !== line && l.y1 > ink.y + 1 && l.y1 < ink.y + ink.h - 1);
    const settle = () => (onItsLine.length || strayed.size) && standing.insert(tightBox(label), tightBox(label));
    const total =
      line && !onLine && !crossed
        ? totalUnderLine(totals, label, line, (b, own) => {
            const at = tightBox(own);
            const other = (o: Box) => overlaps(b, o) && !(o.x === at.x && o.y === at.y);
            return struck(b) || standing.some(b, other);
          })
        : undefined;
    // One that comes back stands in the row of the totals, and is not to read as one line with them ("600 Ø 592").
    const beside = wasAt === undefined ? 0 : label.fontSize * 0.6;
    const onText = (b: Box) => {
      const air = { ...b, x: b.x - beside, w: b.w + 2 * beside };
      return standing.some(air, (o) => overlaps(air, o)) || (!!total && overlaps(b, total.air));
    };
    if (!onLine && !crossed && !total && !struck(ink) && !onText(ink)) {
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
    if (total) starts.push(total.air.x + total.air.w);
    const taken = (b: Box) => struck(b) || onText(b);
    const mayCover = onLine || wasAt !== undefined;
    const places = (crossed && !mayCover ? [] : starts).sort((p, q) => p - q).slice(0, most);
    const clear = (hit: (b: Box) => boolean) =>
      places.find((s) => s >= ink.x && s + ink.w <= row.x + row.w && !hit({ ...ink, x: s }));
    // On its own line, or back at it, it may cover a column, never another text.
    const x = clear(taken) ?? (mayCover ? clear(onText) : undefined);
    if (x === undefined && wasAt !== undefined) {
      label.y = wasAt;
      settle();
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
    // Never past the line's own ends: on a narrow chart the number is wider than the plot, and a plate must not leave the frame.
    const left = Math.max(ink.x - AIR, row.x);
    const right = Math.min(ink.x + ink.w + AIR, row.x + row.w);
    if (right <= left) continue;
    plated.push({
      label,
      plate: {
        kind: "rect",
        x: left,
        y: ink.y,
        w: right - left,
        h: ink.h,
        fill: flatOver(layoutBackground(background) === "transparent" ? "#ffffff" : (background as string), "#ffffff"),
        name: label.name!.replace("-label", "-plate"),
      },
    });
  }
  if (plated.length) bringToFront(nodes, plated);
}
