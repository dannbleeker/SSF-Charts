import { contrastInk, type RectNode, type SceneNode } from "./scene";
import type { ChartStyle } from "./types";
import { dataMarks, type Mark } from "./band-labels";
import { overlaps, tightBox, type Box } from "./collide";
import { contrastRatio, flatOver, inkOnCanvas } from "./color";
import { BoxHash, gridCellRobust } from "./grid";

/** The least contrast a word needs with what is behind it, the one `inkOnCanvas` asks. */
const READS = 2;

/** Reads on a pale ground and on a dark one: the ink of what lies half on each. */
const MID = "#808080";

/** Small spots along `b`, the middle first: enough to say what a word or a line lies on. */
const spotsIn = (b: Box): Box[] =>
  [0.5, 0.2, 0.8].flatMap((fx) =>
    [0.5, 0.2, 0.8].map((fy) => ({ x: b.x + b.w * fx - 0.5, y: b.y + b.h * fy - 0.5, w: 1, h: 1 })),
  );

/** What a node over a zone paints and in which colour: a text, a value line, a target mark. */
function inked(n: SceneNode): { box: Box; color: string; set: (c: string) => void } | undefined {
  if (n.kind === "text" && n.text) return { box: tightBox(n), color: n.color, set: (c) => (n.color = c) };
  if (n.kind !== "line" || !/^(target|value-line)-\d+$/.test(n.name ?? "")) return undefined;
  const box = { x: Math.min(n.x1, n.x2), y: Math.min(n.y1, n.y2), w: Math.abs(n.x2 - n.x1), h: Math.abs(n.y2 - n.y1) };
  return { box, color: n.stroke, set: (c) => (n.stroke = c) };
}

/**
 * The text, the value lines and the target marks over a band or a quadrant, and the captions in the style's `negative` red, in an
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
    for (const spot of spotsIn(ink.box)) {
      const zone = under.filter((z) => overlaps(spot, z.rect)).pop();
      const ground = zone ? flatOver(zone.rect.fill, style.background) : canvas;
      if (!grounds.has(ground) && !marked(spot, zone?.at ?? -1, at)) grounds.add(ground);
    }
    const reads = (color: string) => [...grounds].every((g) => contrastRatio(color, g) >= READS);
    if (reads(ink.color)) return;
    const [first] = grounds;
    const picked = inkOnCanvas(style.text, first, contrastInk(first));
    ink.set(reads(picked) || !reads(MID) ? picked : MID);
  });
}
