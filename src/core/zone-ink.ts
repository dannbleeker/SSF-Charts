import { contrastInk, type LineNode, type RectNode, type SceneNode } from "./scene";
import type { ChartStyle } from "./types";
import { dataMarks, type Mark } from "./band-labels";
import { overlaps, tightBox, type Box } from "./collide";
import { contrastRatio, flatOver, inkOnCanvas } from "./color";
import { BoxHash, gridCellRobust } from "./grid";

/** The least contrast a word needs with what is behind it, the one `inkOnCanvas` asks. */
const READS = 2;

/** Reads on a pale ground and on a dark one: the ink of what lies half on each. */
const MID = "#808080";

const spot = (x: number, y: number): Box => ({ x: x - 0.5, y: y - 0.5, w: 1, h: 1 });

/** Small spots over a word's letters, the middle first: enough to say what it lies on. */
const spotsIn = (b: Box): Box[] =>
  [0.5, 0.2, 0.8].flatMap((fx) => [0.5, 0.3, 0.7].map((fy) => spot(b.x + b.w * fx, b.y + b.h * fy)));

/** Half a line's stroke, and never less than half a spot. */
const halfStroke = (l: LineNode) => Math.max(0.5, (l.strokeWidth ?? 1) / 2);

/**
 * The same along both sides of a line, close enough that one of them falls between two bars it passes. Both sides, since one
 * on the very edge of a band lies half on it.
 */
const spotsAlong = (l: LineNode): Box[] => {
  const [dx, dy] = [l.x2 - l.x1, l.y2 - l.y1];
  const off = halfStroke(l) / (Math.hypot(dx, dy) || 1);
  return [0.5, 0.05, 0.95, 0.15, 0.25, 0.35, 0.65, 0.75, 0.85].flatMap((t) =>
    [-off, off].map((k) => spot(l.x1 + dx * t - dy * k, l.y1 + dy * t + dx * k)),
  );
};

/** What a node over a zone paints and in which colour: a text, a value line, a target mark, a growth or difference arrow. */
function inked(n: SceneNode): { box: Box; spots: () => Box[]; color: string; set: (c: string) => void } | undefined {
  if (n.kind === "text" && n.text) {
    const box = tightBox(n);
    return { box, spots: () => spotsIn(box), color: n.color, set: (c) => (n.color = c) };
  }
  if (n.kind === "arrowhead" && /^(cagr|diff)-head$/.test(n.name ?? "")) {
    const box = { x: n.x - n.size / 2, y: n.y - n.size / 2, w: n.size, h: n.size };
    return { box, spots: () => spotsIn(box), color: n.fill, set: (c) => (n.fill = c) };
  }
  if (n.kind !== "line" || !/^((target|value-line)-\d+|(cagr|diff)-line|diff-level(-to)?)$/.test(n.name ?? ""))
    return undefined;
  const r = halfStroke(n);
  const box = {
    x: Math.min(n.x1, n.x2) - r,
    y: Math.min(n.y1, n.y2) - r,
    w: Math.abs(n.x2 - n.x1) + 2 * r,
    h: Math.abs(n.y2 - n.y1) + 2 * r,
  };
  return { box, spots: () => spotsAlong(n), color: n.stroke, set: (c) => (n.stroke = c) };
}

/**
 * The text, the value lines, the arrows and the target marks over a band or a quadrant, and the captions in the style's `negative` red, in an
 * ink that reads there. Each was drawn in a colour picked for the slide: white point names on a dark slide were lost on a pale
 * band, and the red "R² = ..." on a grey one. What stands on a bar or another mark keeps the ink that was picked for the mark, and
 * so does everything that reads. A word half on a band takes an ink that reads on both halves.
 */
export function inkOverZones(nodes: readonly SceneNode[], style: ChartStyle): void {
  const zones = nodes.flatMap((n, at) =>
    n.kind === "rect" && /^(band|quadrant)-\d+$/.test(n.name ?? "") ? [{ rect: n as RectNode, at }] : [],
  );
  const canvas = flatOver("#ffffff00", style.background);
  let marks: BoxHash<Mark> | undefined;
  const marked = (spot: Box, from: number, to: number) => {
    if (!marks) {
      const all = dataMarks(nodes as SceneNode[]);
      marks = new BoxHash<Mark>(gridCellRobust(all.map((m) => m.box)));
      for (const m of all) marks.insert(m.box, m);
    }
    return marks.some(spot, (m) => m.at > from && m.at < to && overlaps(spot, m.box) && m.hits(spot));
  };
  nodes.forEach((n, at) => {
    const ink = inked(n);
    if (!ink) return;
    const under = zones.filter((z) => z.at < at && overlaps(ink.box, z.rect));
    if (!under.length && ink.color !== style.negative) return;
    const grounds = new Set<string>();
    for (const spot of ink.spots()) {
      // The last drawn is the one on top.
      let top = under.length - 1;
      while (top >= 0 && !overlaps(spot, under[top].rect)) top--;
      const zone = top < 0 ? undefined : under[top];
      const ground = zone ? flatOver(zone.rect.fill, style.background) : canvas;
      if (!grounds.has(ground) && !marked(spot, zone?.at ?? -1, at)) grounds.add(ground);
    }
    const reads = (color: string) => [...grounds].every((g) => contrastRatio(color, g) >= READS);
    if (reads(ink.color)) return;
    const [first] = grounds;
    const picked = inkOnCanvas(style.text, first, contrastInk(first));
    // On a mid-grey slide neither the first ground's ink nor the grey between reads: black or white may.
    ink.set([picked, MID, "#ffffff", "#000000"].find(reads) ?? picked);
  });
}
