import { textWidth, type SceneNode, type TextNode, type WedgeNode } from "../scene";

/** Where a label's ink is: its text laid in its box by its alignment, and the height of the letters rather than of the line. */
function inkBox(t: TextNode) {
  const w = textWidth(t.text, t.fontSize, t.bold);
  const x = t.align === "right" ? t.x + t.w - w : t.align === "center" ? t.x + (t.w - w) / 2 : t.x;
  const m = t.y + t.h / 2;
  return { x0: x, x1: x + w, y0: m - t.fontSize * 0.44, y1: m + t.fontSize * 0.57 };
}

/** Whether (x, y) is on a wedge or ring segment as drawn. */
function onWedge(w: WedgeNode, x: number, y: number): boolean {
  const dx = x - w.cx;
  const dy = y - w.cy;
  const d = Math.hypot(dx, dy);
  if (d > w.r || d < w.innerR) return false;
  const span = w.endAngle - w.startAngle;
  if (span >= 359.99) return true;
  const into = ((((Math.atan2(dx, -dy) * 180) / Math.PI - w.startAngle) % 360) + 360) % 360;
  return into <= span;
}

/**
 * The slices whose OUTSIDE label is printed over a wedge, its own included: the name is then read as the name of the slice
 * under it. A label inside its wedge (centred) is checked against its own wedge elsewhere (`planInside`) and is left out.
 * Sampled on a grid over the ink box, as the label sweep does. Returned as the label's name without "label-" (a slice's
 * index, or "other").
 */
export function slicesLabelledOverWedges(nodes: SceneNode[]): string[] {
  const wedges = nodes.filter((n): n is WedgeNode => n.kind === "wedge");
  const out: string[] = [];
  for (const n of nodes) {
    if (n.kind !== "text" || !n.text || n.align === "center" || !/^label-/.test(n.name ?? "")) continue;
    const b = inkBox(n);
    const over = wedges.some((w) =>
      [0, 0.25, 0.5, 0.75, 1].some((fx) =>
        [0, 0.5, 1].some((fy) => onWedge(w, b.x0 + (b.x1 - b.x0) * fx, b.y0 + (b.y1 - b.y0) * fy)),
      ),
    );
    if (over) out.push(n.name!.slice("label-".length));
  }
  return out;
}

/**
 * The pairs of outside labels, neighbours down one side of the pie, that are out of their slices' order (the lower slice's
 * name above the upper's on the right, or the other way round on the left), as "upper|lower" slice names. A name hung
 * out past its neighbours' can overtake the one before it; an exploded slice's own label hangs from its own, moved,
 * centre and is not part of the order.
 */
export function pairsOutOfOrder(nodes: SceneNode[], exploded: ReadonlySet<string>): string[] {
  const out: string[] = [];
  for (const align of ["left", "right"] as const) {
    const side = nodes
      .filter(
        (n): n is TextNode => n.kind === "text" && !!n.text && n.align === align && /^label-\d+$/.test(n.name ?? ""),
      )
      .map((n) => ({ key: n.name!.slice("label-".length), y: n.y + n.h / 2 }))
      .filter((l) => !exploded.has(l.key))
      .sort((a, b) => Number(a.key) - Number(b.key));
    side.forEach((l, k) => {
      const prev = side[k - 1];
      if (prev && (align === "left" ? l.y < prev.y - 0.01 : l.y > prev.y + 0.01)) out.push(`${prev.key}|${l.key}`);
    });
  }
  return out;
}
