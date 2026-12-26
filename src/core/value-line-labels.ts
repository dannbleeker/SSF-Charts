import type { LineNode, RectNode, SceneNode, TextNode } from "./scene";
import { flatOver, layoutBackground } from "./color";
import { BoxHash, gridCellRobust } from "./grid";
import { bringToFront, dataMarks, inkBox, paint, type Mark } from "./band-labels";
import { overlaps, tightBox, type Box } from "./collide";

/** The air kept between a value line's number and the column or text beside it, in points. */
const AIR = 2;

/** The places along a line tried for one number: a chart of thousands of columns must not make each number read them all. */
const MAX_PLACES = 200;

/**
 * A value line's number stands at the left end of its line, where the first column can stand under it: "1,500" half on
 * white and half on the grey of a waterfall's first total, which is unreadable. It stays where no shape is under it.
 * Else it takes the first place along its line, from the left, that holds it clear of the columns and the other text: the
 * gap between two columns, or past the last. Else it stays and a plate in the chart's background goes under it, as under a
 * band's name over a 100% stack (`settleBandLabels`).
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

  const onItsLine = labels.filter((l) => l.valign === "middle");
  const struck = (b: Box) => {
    const ink = paint(b);
    return covering.some(ink, (m) => overlaps(ink, m.box) && m.hits(ink));
  };
  const blocked = (b: Box) => struck(b) || standing.some(b, (o) => overlaps(b, o));
  const plated: { label: TextNode; plate: RectNode }[] = [];
  for (const label of [...labels.filter((l) => l.valign !== "middle"), ...onItsLine]) {
    const line = lines.get(label.name!.replace("-label", ""));
    const onLine = label.valign === "middle" && !!line;
    if (onLine) label.y = line.y1 - label.h / 2;
    const ink = inkBox(label);
    // Another value line through it runs the whole way across, so no place along the line is clear of it: a plate.
    const crossed = [...lines.values()].some((l) => l !== line && l.y1 > ink.y + 1 && l.y1 < ink.y + ink.h - 1);
    const settle = () => onItsLine.length && standing.insert(tightBox(label), tightBox(label));
    if (!onLine && !crossed && !struck(ink)) {
      settle();
      continue;
    }
    // Each place a column or text ends is where a gap begins.
    const row = { x: line?.x1 ?? ink.x, y: ink.y, w: (line?.x2 ?? ink.x) - (line?.x1 ?? ink.x), h: ink.h };
    const starts: number[] = onLine ? [ink.x] : [];
    const end = (b: Box) => {
      if (overlaps(row, b)) starts.push(b.x + b.w + AIR);
      return false;
    };
    covering.some(paint(row), (m) => end(m.box));
    standing.some(row, end);
    const places = (crossed && !onLine ? [] : starts).sort((p, q) => p - q).slice(0, MAX_PLACES);
    const clear = (hit: (b: Box) => boolean) =>
      places.find((s) => s >= ink.x && s + ink.w <= row.x + row.w && !hit({ ...ink, x: s }));
    // On its own line it may cover a column, never another text.
    const x = clear(blocked) ?? (onLine ? clear((b) => standing.some(b, (o) => overlaps(b, o))) : undefined);
    if (x !== undefined) {
      label.x = x;
      label.w = ink.w + 4;
      ink.x = x;
    }
    settle();
    if (x !== undefined && !onLine) continue;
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
