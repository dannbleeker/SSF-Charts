import type { ChartConfig, ChartStyle } from "../types";
import { textWidth, type LineNode, type TextNode, type WedgeNode } from "../scene";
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
  /** Where the radial first leg ends, out on the ring the labels hang from. */
  elbow: Pt;
  label: TextNode;
  /** The label hangs on the right of the ring, so its near end is its left one. */
  rightHalf: boolean;
}

/** The gap a leader leaves between its end and the label's ink. */
const GAP = 2;
/** What a leader must stay clear of, in points beyond a label's ink. */
const CLEAR = 0.5;
/** How far inside a wedge a leader must be to count as in it: it may touch the rim. */
const WEDGE_PAD = -1;

/** Whether the point (`x`, `y`) is inside the wedge or ring segment, `pad` points from its edges. */
export function inWedge(w: WedgeNode, x: number, y: number, pad: number): boolean {
  const dx = x - w.cx;
  const dy = y - w.cy;
  const d = Math.hypot(dx, dy);
  if (d > w.r - pad || d < w.innerR + pad) return false;
  const span = w.endAngle - w.startAngle;
  if (span >= 359.99) return true;
  const into = ((((Math.atan2(dx, -dy) * 180) / Math.PI - w.startAngle) % 360) + 360) % 360;
  if (into > span) return false;
  for (const a of [w.startAngle, w.endAngle]) {
    const ex = Math.sin((a * Math.PI) / 180);
    const ey = -Math.cos((a * Math.PI) / 180);
    const off = Math.abs(dx * ey - dy * ex);
    if ((dx * ex + dy * ey > 0 ? off : d) < pad) return false;
  }
  return true;
}

/** How far along `a`-`b` (0 to 1) the first point inside any of `wedges` is, or `null`: the leader of a slice may touch the rim of its own and no other. */
function firstEntry(a: Pt, b: Pt, wedges: WedgeNode[]): number | null {
  const steps = Math.max(8, Math.ceil(Math.hypot(b.x - a.x, b.y - a.y) / 0.5));
  for (let k = 0; k <= steps; k++) {
    const x = a.x + ((b.x - a.x) * k) / steps;
    const y = a.y + ((b.y - a.y) * k) / steps;
    if (wedges.some((w) => inWedge(w, x, y, WEDGE_PAD))) return k / steps;
  }
  return null;
}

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
function endsOf(job: LeaderJob, from: Pt): Pt[] {
  const own = inkBoxOf(job.label);
  const x = Math.min(Math.max(from.x, own.x0 + 1), own.x1 - 1);
  const ends = [
    { x: job.rightHalf ? own.x0 - GAP : own.x1 + GAP, y: (own.y0 + own.y1) / 2 },
    { x, y: own.y1 + GAP },
    { x, y: own.y0 - GAP },
  ];
  // Nearest the wedge first: a short leader is a clear one.
  return ends.sort((a, b) => Math.hypot(a.x - from.x, a.y - from.y) - Math.hypot(b.x - from.x, b.y - from.y));
}

/** How many things a leader would run through or cross: label ink, other leaders. */
function trouble(line: LineNode, boxes: InkBox[], others: LineNode[], wedges: WedgeNode[]): number {
  const a = { x: line.x1, y: line.y1 };
  const b = { x: line.x2, y: line.y2 };
  const into = firstEntry(a, b, wedges) === null ? 0 : 1;
  return boxes.filter((box) => hitsBox(a, b, box, CLEAR)).length + others.filter((o) => crosses(line, o)).length + into;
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
  wedges: WedgeNode[],
): { lines: LineNode[]; failed: number[] } {
  const boxes = labels.map(inkBoxOf);
  const seg = (p: Pt, q: Pt, name: string): LineNode => ({
    kind: "line",
    x1: p.x,
    y1: p.y,
    x2: q.x,
    y2: q.y,
    stroke: style.mutedText,
    strokeWidth: 0.75,
    name,
  });
  // A leader of a moved label is one straight line to the label where that stays clear, and otherwise two legs: radial out
  // of its own wedge, as an unmoved one is, and then straight to the label. A single line from the rim to a label some way
  // along the ring cuts across the rim in between and over the wedges beside its own.
  const options = jobs.map((job) => {
    const a = clampToFrame(job.from, cfg);
    const m = clampToFrame(job.elbow, cfg);
    return endsOf(job, m).flatMap((e) => {
      const b = clampToFrame(e, cfg);
      return [[seg(a, b, job.name)], [seg(a, m, job.name), seg(m, b, job.name)]];
    });
  });
  const foreignOf = jobs.map((job) => wedges.filter((w) => w.name !== job.name.replace(/^leader-/, "slice-")));
  const clearOf = options.map((opts, k) =>
    opts.filter((legs) => legs.every((l) => trouble(l, boxes, fixed, foreignOf[k]) === 0)),
  );
  const hits = (x: LineNode[], y: LineNode[]) => x.some((l) => y.some((o) => crosses(l, o)));
  const pick: (LineNode[] | null)[] = jobs.map(() => null);
  let budget = 20000;
  const dfs = (k: number): boolean => {
    if (k === jobs.length) return true;
    for (const legs of clearOf[k]) {
      if (budget-- < 0) return false;
      if (pick.slice(0, k).some((o) => hits(legs, o as LineNode[]))) continue;
      pick[k] = legs;
      if (dfs(k + 1)) return true;
    }
    pick[k] = null;
    return false;
  };
  if (dfs(0)) return { lines: (pick as LineNode[][]).flat(), failed: [] };
  // No clear set: keep the jobs of the larger shares that can be drawn clear of each other, and report the rest.
  const kept: LineNode[][] = [];
  const failed: number[] = [];
  jobs.forEach((_, k) => {
    const ok = clearOf[k].find((legs) => !kept.some((o) => hits(legs, o)));
    if (ok) kept.push(ok);
    else failed.push(k);
  });
  return { lines: kept.flat(), failed };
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

/**
 * Every leader shortened where it would enter a wedge that is not its own (an exploded slice stands out over its
 * neighbour's leader), to the point just before it. A leader that would be left under a point long is left as it is:
 * it points at the wrong place either way and is not what is wrong with it.
 */
export function trimLeadersAtWedges(leaders: LineNode[], wedges: WedgeNode[]): void {
  for (const ld of leaders) {
    const own = ld.name?.replace(/^leader-/, "slice-");
    const t = firstEntry(
      { x: ld.x1, y: ld.y1 },
      { x: ld.x2, y: ld.y2 },
      wedges.filter((w) => w.name !== own),
    );
    if (t === null) continue;
    const len = Math.hypot(ld.x2 - ld.x1, ld.y2 - ld.y1);
    const keep = Math.max(0, t * len - 0.5) / (len || 1);
    ld.x2 = ld.x1 + (ld.x2 - ld.x1) * keep;
    ld.y2 = ld.y1 + (ld.y2 - ld.y1) * keep;
  }
}
