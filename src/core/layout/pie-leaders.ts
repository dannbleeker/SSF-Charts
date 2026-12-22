import type { ChartConfig, ChartStyle } from "../types";
import { textWidth, type LineNode, type TextNode } from "../scene";
import { clampToFrame } from "./pie-labels";

/** A point on the page. */
interface Pt {
  x: number;
  y: number;
}

/** A label's ink: a `valign: middle` label's text is 0.44 of its size above the line through its middle and 0.57 below. */
export interface InkBox {
  x0: number;
  y0: number;
  x1: number;
  y1: number;
}

/** A text node's ink, as the sweeps measure it. */
export function inkBoxOf(t: TextNode): InkBox {
  const w = textWidth(t.text, t.fontSize, t.bold);
  const x = t.align === "right" ? t.x + t.w - w : t.align === "center" ? t.x + (t.w - w) / 2 : t.x;
  const mid = t.y + t.h / 2;
  return { x0: x, y0: mid - t.fontSize * 0.44, x1: x + w, y1: mid + t.fontSize * 0.57 };
}

/** A leader still to be drawn: the arc point it starts at and the label it runs to. */
export interface LeaderJob {
  name: string;
  from: Pt;
  label: TextNode;
  /** The label hangs on the right of the ring, so its near end is its left one. */
  rightHalf: boolean;
}

/** The gap a leader leaves between its end and the label's ink. */
const GAP = 2;
/** What a leader must stay clear of, in points beyond a label's ink. */
const CLEAR = 0.5;

/** Whether the segment `a`-`b` passes through a box (Liang-Barsky). */
function hitsBox(a: Pt, b: Pt, box: InkBox, pad: number): boolean {
  let t0 = 0;
  let t1 = 1;
  const d = { x: b.x - a.x, y: b.y - a.y };
  const edges: [number, number][] = [
    [-d.x, a.x - (box.x0 - pad)],
    [d.x, box.x1 + pad - a.x],
    [-d.y, a.y - (box.y0 - pad)],
    [d.y, box.y1 + pad - a.y],
  ];
  for (const [p, q] of edges) {
    if (p === 0) {
      if (q < 0) return false;
      continue;
    }
    const r = q / p;
    if (p < 0) t0 = Math.max(t0, r);
    else t1 = Math.min(t1, r);
    if (t0 > t1) return false;
  }
  return true;
}

/** Whether two segments cross each other (not merely meet at an end). */
function crosses(a: LineNode, b: LineNode): boolean {
  const o = (px: number, py: number, qx: number, qy: number, rx: number, ry: number) =>
    Math.sign((qx - px) * (ry - py) - (qy - py) * (rx - px));
  const d1 = o(a.x1, a.y1, a.x2, a.y2, b.x1, b.y1);
  const d2 = o(a.x1, a.y1, a.x2, a.y2, b.x2, b.y2);
  const d3 = o(b.x1, b.y1, b.x2, b.y2, a.x1, a.y1);
  const d4 = o(b.x1, b.y1, b.x2, b.y2, a.x2, a.y2);
  return d1 * d2 < 0 && d3 * d4 < 0;
}

/** The ends a job's leader may take: the label's near end, and the bottom and top edges at the x nearest the wedge. */
function endsOf(job: LeaderJob): Pt[] {
  const own = inkBoxOf(job.label);
  const x = Math.min(Math.max(job.from.x, own.x0 + 1), own.x1 - 1);
  const ends = [
    { x: job.rightHalf ? own.x0 - GAP : own.x1 + GAP, y: (own.y0 + own.y1) / 2 },
    { x, y: own.y1 + GAP },
    { x, y: own.y0 - GAP },
  ];
  // Nearest the wedge first: a short leader is a clear one.
  return ends.sort(
    (a, b) => Math.hypot(a.x - job.from.x, a.y - job.from.y) - Math.hypot(b.x - job.from.x, b.y - job.from.y),
  );
}

/** How many things a leader would run through or cross: label ink, other leaders. */
function trouble(line: LineNode, boxes: InkBox[], others: LineNode[]): number {
  const a = { x: line.x1, y: line.y1 };
  const b = { x: line.x2, y: line.y2 };
  return boxes.filter((box) => hitsBox(a, b, box, CLEAR)).length + others.filter((o) => crosses(line, o)).length;
}

/**
 * The leaders of the labels that were moved off their slice's height. A moved
 * label's leader may not run through ANY label's ink, its own included, nor
 * cross another leader, so each is drawn to the end of the label that suits where
 * its wedge is: the near end, or the bottom or top edge. The edge is the one for a
 * wedge near 12 and 6 o'clock, where the label lies above or below it and its near
 * end is the side away from the wedge.
 *
 * A search over the three ends of each leader finds a set with nothing in the
 * way. `failed` are the jobs of the smallest shares that stand in the way where
 * there is none: their labels are left out by the caller, since a pointer that
 * crosses another is worse than no name. `fixed` are the leaders already drawn.
 */
export function routeLeaders(
  jobs: LeaderJob[],
  labels: TextNode[],
  fixed: LineNode[],
  cfg: ChartConfig,
  style: ChartStyle,
): { lines: LineNode[]; failed: number[] } {
  const boxes = labels.map(inkBoxOf);
  const options = jobs.map((job) => {
    const a = clampToFrame(job.from, cfg);
    return endsOf(job).map((e): LineNode => {
      const b = clampToFrame(e, cfg);
      return {
        kind: "line",
        x1: a.x,
        y1: a.y,
        x2: b.x,
        y2: b.y,
        stroke: style.mutedText,
        strokeWidth: 0.75,
        name: job.name,
      };
    });
  });
  const clearOf = options.map((opts) => opts.filter((l) => trouble(l, boxes, fixed) === 0));
  const pick: (LineNode | null)[] = jobs.map(() => null);
  let budget = 20000;
  const dfs = (k: number): boolean => {
    if (k === jobs.length) return true;
    for (const l of clearOf[k]) {
      if (budget-- < 0) return false;
      if (pick.slice(0, k).some((o) => crosses(l, o as LineNode))) continue;
      pick[k] = l;
      if (dfs(k + 1)) return true;
    }
    pick[k] = null;
    return false;
  };
  if (dfs(0)) return { lines: pick as LineNode[], failed: [] };
  // No clear set: keep the jobs of the larger shares that can be drawn clear of each other, and report the rest.
  const lines: LineNode[] = [];
  const failed: number[] = [];
  jobs.forEach((_, k) => {
    const ok = clearOf[k].find((l) => !lines.some((o) => crosses(l, o)));
    if (ok) lines.push(ok);
    else failed.push(k);
  });
  return { lines, failed };
}

/**
 * A leader that stayed radial, shortened where a moved label has been put across
 * its end: the label is where it is to make room, so it is the leader that gives
 * way, to the point just before the label's ink.
 */
export function trimLeadersAtLabels(leaders: LineNode[], moved: TextNode[]): void {
  const boxes = moved.map(inkBoxOf);
  for (const ld of leaders) {
    const a = { x: ld.x1, y: ld.y1 };
    const b = { x: ld.x2, y: ld.y2 };
    for (const box of boxes) {
      if (!hitsBox(a, b, box, CLEAR)) continue;
      const steps = 50;
      for (let k = steps - 1; k >= 0; k--) {
        const q = { x: a.x + ((b.x - a.x) * k) / steps, y: a.y + ((b.y - a.y) * k) / steps };
        if (hitsBox(a, q, box, CLEAR)) continue;
        ld.x2 = q.x;
        ld.y2 = q.y;
        b.x = q.x;
        b.y = q.y;
        break;
      }
    }
  }
}
