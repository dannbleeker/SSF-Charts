/**
 * The numbers of an upright combo's lines at their low points. `layoutCombo` is the only caller, after the numbers
 * have been kept off one another.
 */
import { type LineNode, type RectNode, type SceneNode, type TextNode } from "../scene";
import { type Box, tightBox } from "../collide";
import { BoxHash, gridCellsRobust } from "../grid";
import { besidePoint, lineMeetsBox, MAX_LABELS } from "./line-labels";
import { FillIndex, inkOverFill } from "./combo-fill-index";

const meets = (a: Box, b: Box) => a.x < b.x + b.w && b.x < a.x + a.w && a.y < b.y + b.h && b.y < a.y + a.h;

/** For each line's category (`li-c`), the category the stretch leaving it ends at, read off the names in drawing order. */
function nextStretches(names: Iterable<string>): Map<string, number> {
  const next = new Map<string, number>();
  const reached = new Map<string, string>();
  for (const name of names) {
    const m = /^combo-(marker|line)-(\d+)-(\d+)$/.exec(name);
    if (!m) continue;
    const [, kind, li, c] = m;
    if (kind === "marker") reached.set(li, c);
    else if (reached.has(li)) next.set(`${li}-${reached.get(li)}`, Number(c));
  }
  return next;
}

/** The box a straight line runs in. */
const spanOf = (l: LineNode): Box => ({
  x: Math.min(l.x1, l.x2),
  y: Math.min(l.y1, l.y2),
  w: Math.abs(l.x2 - l.x1),
  h: Math.abs(l.y2 - l.y1),
});

/**
 * At a dip both arms of the line run through a wide number over the point, and on a steep climb one of them does. It goes under
 * the point, or beside it (`besidePoint`), as on a line chart, where it stands clear of the other numbers, marks and lines there, on a column or off it but not across a column's edge.
 */
export function settleDipNumbers(nodes: readonly SceneNode[], background: string, plotBottom: number): void {
  const byName = new Map<string, SceneNode>();
  const things: { box: Box; node: SceneNode }[] = [];
  for (const node of nodes) {
    const name = node.name ?? "";
    if (node.kind === "text" && node.text) things.push({ box: tightBox(node), node });
    else if (node.kind === "line" && name.startsWith("combo-line-")) things.push({ box: spanOf(node), node });
    else if (node.kind === "rect" && /^(combo-marker|seg|bar)-/.test(name)) things.push({ box: node, node });
    else continue;
    if (name.startsWith("combo-")) byName.set(name, node);
  }
  const labels = things.filter(({ node }) => /^combo-label-\d+-\d+$/.test(node.name ?? ""));
  if (labels.length > MAX_LABELS) return;
  const index = new BoxHash<(typeof things)[number]>(gridCellsRobust(things.map((t) => t.box)));
  for (const t of things) index.insert(t.box, t);
  const after = nextStretches(byName.keys());
  const fills = new FillIndex(nodes);
  for (const entry of labels) {
    const label = entry.node as TextNode;
    const [, li, c] = /^combo-label-(\d+)-(\d+)$/.exec(label.name!)!;
    const mark = byName.get(`combo-marker-${li}-${c}`) as RectNode | undefined;
    // The stretch that ends here, and the next one, which ends further on where a gap is bridged.
    const next = after.get(`${li}-${c}`);
    const arms = [Number(c), next]
      .map((k) => byName.get(`combo-line-${li}-${k}`))
      .filter((l): l is LineNode => l?.kind === "line");
    if (!mark || !arms.length) continue;
    const pointY = mark.y + mark.h / 2;
    const ink = entry.box;
    const core = { x: ink.x + 1, y: ink.y, w: ink.w - 2, h: ink.h * 0.8 };
    if (!arms.some((l) => lineMeetsBox(l, core))) continue;
    const under = pointY + label.fontSize * 0.3;
    const taken = (box: Box) =>
      index.some(box, ({ box: b, node: n }) => {
        if (n === label || n === mark) return false;
        if (n.kind === "line") return lineMeetsBox(n, box);
        if (!meets(b, box)) return false;
        if (n.kind !== "rect" || n.name!.startsWith("combo-")) return true;
        return b.x > box.x || b.x + b.w < box.x + box.w || b.y > box.y || b.y + b.h < box.y + box.h;
      });
    const box = [{ ...ink, y: under }, ...besidePoint(ink, under)].find(
      (b) => b.x >= 0 && b.y + b.h <= plotBottom && !taken(b),
    );
    if (!box) continue;
    label.x += box.x - ink.x;
    label.y += box.y - ink.y;
    entry.box = box;
    index.insert(box, entry);
    inkOverFill(label, fills, background);
  }
}
