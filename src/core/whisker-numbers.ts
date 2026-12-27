import { maxOf, minOf } from "./agg";
import { overlaps, tightBox, type Box } from "./collide";
import type { RectNode, SceneNode, TextNode } from "./scene";

/** One category's bars by series, their numbers, its whisker's stem and caps, and its target tick. */
interface Column {
  bars: Map<string, RectNode>;
  numbers: { node: TextNode; series: string }[];
  whisker: Box[];
  tick: Box[];
}

/** The categories that have a whisker. */
function columnsWithWhiskers(nodes: readonly SceneNode[]): Column[] {
  const columns = new Map<string, Column>();
  const at = (c: string) => {
    const found: Column = columns.get(c) ?? { bars: new Map(), numbers: [], whisker: [], tick: [] };
    columns.set(c, found);
    return found;
  };
  for (const n of nodes) {
    const bar = /^(?:seg|label)-(\d+)-(\d+)$/.exec(n.name ?? "");
    if (bar && n.kind === "rect") at(bar[2]).bars.set(bar[1], n);
    else if (bar && n.kind === "text" && n.text) at(bar[2]).numbers.push({ node: n, series: bar[1] });
    const line = n.kind === "line" ? /^(error|target)-(?:cap-(?:hi|lo)-)?(\d+)$/.exec(n.name ?? "") : null;
    if (!line || n.kind !== "line") continue;
    const pad = Math.max(1, (n.strokeWidth ?? 1) / 2);
    at(line[2])[line[1] === "error" ? "whisker" : "tick"].push({
      x: Math.min(n.x1, n.x2) - pad,
      y: Math.min(n.y1, n.y2) - pad,
      w: Math.abs(n.x2 - n.x1) + 2 * pad,
      h: Math.abs(n.y2 - n.y1) + 2 * pad,
    });
  }
  return [...columns.values()].filter((c) => c.whisker.length);
}

/**
 * The lower half of an error bar runs down into its bar, through the number in the middle of it. The number goes to the part
 * of the bar the whisker leaves, or else beside the stem, where it fits there inside the bar and clear of everything else in
 * that column. With no such place it stays.
 */
export function clearNumbersOfWhiskers(nodes: readonly SceneNode[], horizontal: boolean): void {
  const [at, size, across, width] = horizontal ? (["x", "w", "y", "h"] as const) : (["y", "h", "x", "w"] as const);
  for (const { bars, numbers, whisker, tick } of columnsWithWhiskers(nodes))
    for (const { node, series } of numbers) {
      const ink = tightBox(node);
      const bar = bars.get(series);
      const inside = (b: Box) =>
        !!bar && b.x >= bar.x && b.y >= bar.y && b.x + b.w <= bar.x + bar.w && b.y + b.h <= bar.y + bar.h;
      if (!bar || !inside(ink) || !whisker.some((b) => overlaps(ink, b))) continue;
      const from = minOf(whisker.map((b) => b[at]));
      const to = maxOf(whisker.map((b) => b[at] + b[size]));
      const level = whisker.filter((b) => b[at] < ink[at] + ink[size] && ink[at] < b[at] + b[size]);
      const spots: Box[] = [
        { ...ink, [at]: (to + bar[at] + bar[size] - ink[size]) / 2 },
        { ...ink, [at]: (bar[at] + from - ink[size]) / 2 },
        { ...ink, [across]: maxOf(level.map((b) => b[across] + b[width])) + 1 },
        { ...ink, [across]: minOf(level.map((b) => b[across])) - 1 - ink[width] },
      ];
      const others = [
        ...whisker,
        ...tick,
        ...numbers.flatMap((o) => (o.node === node || !o.node.text ? [] : [tightBox(o.node)])),
      ];
      const free = spots.find((b) => inside(b) && !others.some((o) => overlaps(b, o)));
      if (!free) continue;
      node.x += free.x - ink.x;
      node.y += free.y - ink.y;
    }
}
