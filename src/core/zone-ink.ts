import { contrastInk, type RectNode, type SceneNode, type TextNode } from "./scene";
import type { ChartStyle } from "./types";
import { dataMarks, type Mark } from "./band-labels";
import { overlaps, tightBox, type Box } from "./collide";
import { contrastRatio, flatOver, inkOnCanvas } from "./color";
import { BoxHash, gridCellRobust } from "./grid";

/** The least contrast a word needs with what is behind it, the one `inkOnCanvas` asks. */
const READS = 2;

/** The middle of what a text paints. */
const middle = (t: TextNode): Box => {
  const b = tightBox(t);
  return { x: b.x + b.w / 2 - 0.5, y: b.y + b.h / 2 - 0.5, w: 1, h: 1 };
};

/**
 * The text over a band or a quadrant, and the captions in the style's `negative` red, in an ink that reads there. Each was drawn
 * in a colour picked for the slide: white point names on a dark slide were lost on a pale band, and the red "R² = ..." on a grey
 * one. A text on a bar or another mark keeps the ink that was picked for the mark, and so does every text that reads.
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
    if (n.kind !== "text" || !n.text) return;
    const spot = middle(n);
    let zone: (typeof zones)[number] | undefined;
    for (const z of zones) if (z.at < at && overlaps(spot, z.rect)) zone = z;
    if (!zone && n.color !== style.negative) return;
    const behind = zone ? flatOver(zone.rect.fill, style.background) : canvas;
    if (contrastRatio(n.color, behind) >= READS || marked(spot, zone?.at ?? -1, at)) return;
    n.color = inkOnCanvas(style.text, behind, contrastInk(behind));
  });
}
