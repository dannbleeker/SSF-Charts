import { textWidth } from "../../src/core/scene";
import type { Scene, TextNode } from "../../src/core/scene";

/**
 * The ink of a text node and the repo's overlap rule: two texts overlap when the
 * paint they share is more than a point squared (the rule `overlap-budget` and
 * the frame gate use). Shared by the tests that pin one label-collision defect
 * each, so they all measure the same way.
 */
export const inkOf = (t: TextNode) => {
  const w = textWidth(t.text, t.fontSize, t.bold);
  const x = t.align === "right" ? t.x + t.w - w : t.align === "center" ? t.x + (t.w - w) / 2 : t.x;
  const base =
    t.valign === "top"
      ? t.y + t.fontSize
      : t.valign === "bottom"
        ? t.y + t.h - t.fontSize * 0.25
        : t.y + t.h / 2 + t.fontSize * 0.36;
  return { x0: x, y0: base - t.fontSize * 0.8, x1: x + w, y1: base + t.fontSize * 0.21 };
};

export const sharedInk = (a: TextNode, b: TextNode): number => {
  const p = inkOf(a);
  const q = inkOf(b);
  const w = Math.min(p.x1, q.x1) - Math.max(p.x0, q.x0);
  const h = Math.min(p.y1, q.y1) - Math.max(p.y0, q.y0);
  return w > 0 && h > 0 ? w * h : 0;
};

export const textsOf = (scene: Scene): TextNode[] =>
  scene.nodes.filter((n): n is TextNode => n.kind === "text" && !!String(n.text).trim());

/** Every pair of texts whose names pass `pick` (one name or both) and that share more than a point squared. */
export function overlappingPairs(scene: Scene, pick: (a: string, b: string) => boolean): string[] {
  const ts = textsOf(scene);
  const out: string[] = [];
  for (let i = 0; i < ts.length; i++)
    for (let j = i + 1; j < ts.length; j++) {
      if (!pick(ts[i].name ?? "", ts[j].name ?? "")) continue;
      const area = sharedInk(ts[i], ts[j]);
      if (area > 1) out.push(`${ts[i].name} "${ts[i].text}" / ${ts[j].name} "${ts[j].text}" ${area.toFixed(1)}pt2`);
    }
  return out;
}
