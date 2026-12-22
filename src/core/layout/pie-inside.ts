import { polar, textWidth } from "../scene";

/** How much of a label's ink is held clear of its wedge's edges, in points. */
const MARGIN = 1;
/** A label's ink, in multiples of its size: above and below the line through the middle of its box (as `pie-labels` has it). */
const INK_UP = 0.44;
const INK_DOWN = 0.57;
const STEP = 3;

/** A slice as the inside labels see it: where it starts, how wide it is, and the label it would carry. */
export interface InsideSlice {
  /** Degrees clockwise from 12 o'clock. */
  a0: number;
  span: number;
  /** The name's length in characters. */
  nameLen: number;
  /** The label with the name cut to its first `keep` characters and an ellipsis (`null`: the whole name). */
  label: (keep: number | null) => string;
  /** Whether the whole label would fit OUTSIDE the ring, where a label that cannot stay inside may go. */
  outsideHolds: boolean;
}

/** Where an inside label's middle is, from its slice's centre, and what it says. */
export interface InsidePlace {
  dx: number;
  dy: number;
  text: string;
}

/** What `planInside` decides: the one size, and for each slice its place, or `null` for a slice whose label goes outside. */
export interface InsidePlan {
  fs: number;
  at: (InsidePlace | null)[];
}

/** The angle of a point from the centre, in degrees clockwise from 12 o'clock. */
const angleOf = (dx: number, dy: number) => ((Math.atan2(dx, -dy) * 180) / Math.PI + 360) % 360;

/** Whether the point (`dx`, `dy`) from a wedge's centre is inside it, `MARGIN` clear of its straight edges and its rim. */
function holds(dx: number, dy: number, rr: number, a0: number, span: number): boolean {
  const d = Math.hypot(dx, dy);
  if (d > rr - MARGIN) return false;
  if (span >= 360) return true;
  const into = (((angleOf(dx, dy) - a0) % 360) + 360) % 360;
  if (into > span) return false;
  // Clear of each edge ray: the perpendicular distance when the point lies beside the ray, else its distance from the centre.
  for (const a of [a0, a0 + span]) {
    const ex = Math.sin((a * Math.PI) / 180);
    const ey = -Math.cos((a * Math.PI) / 180);
    const along = dx * ex + dy * ey;
    const off = Math.abs(dx * ey - dy * ex);
    if ((along > 0 ? off : d) < MARGIN) return false;
  }
  return true;
}

/** Whether a label of `width` and size `f`, its middle at (`x`, `y`) from the wedge's centre, has all its ink inside the wedge. */
function inkInside(x: number, y: number, width: number, f: number, rr: number, a0: number, span: number): boolean {
  const xs: number[] = [];
  const n = Math.max(1, Math.ceil(width / STEP));
  for (let k = 0; k <= n; k++) xs.push(x - width / 2 + (width * k) / n);
  for (const py of [y - f * INK_UP, y + f * INK_DOWN, y + f * (INK_DOWN - INK_UP) * 0.5])
    for (const px of xs) if (!holds(px, py, rr, a0, span)) return false;
  return true;
}

/**
 * Where a label of `text` at size `f` goes inside a wedge: at the middle of the
 * wedge, 0.62 of the way out, as ever, and if the ink does not lie inside the wedge
 * there, at the nearest place in the wedge where it does. `null` where there is none.
 *
 * MEASURED AS THE TEXT IS DRAWN: a horizontal box of the text's own width and
 * height against the wedge's own shape at that height, and not the chord across the
 * wedge at the label's radius, which is the width of a line at right angles to the
 * wedge and says nothing about a label that lies along it: a name on a wedge that
 * points to 3 o'clock runs from the middle of the pie to past its rim.
 */
function place(s: InsideSlice, text: string, f: number, rr: number): InsidePlace | null {
  const w = textWidth(text, f);
  const mid = s.a0 + s.span / 2;
  // The same arithmetic as the label has always been placed with, so the chart that needs no help is not moved by a rounding.
  const home = polar(0, 0, rr * 0.62, mid);
  if (inkInside(home.x, home.y, w, f, rr, s.a0, s.span)) return { dx: home.x, dy: home.y, text };
  let best: { x: number; y: number; d: number } | null = null;
  const edge = Math.min(s.span, 360);
  for (let k = 0; k <= 24; k++) {
    const radius = rr * (0.2 + k * 0.03);
    for (let a = 0; a <= edge; a += 2) {
      const ang = ((s.a0 + a) * Math.PI) / 180;
      const x = Math.sin(ang) * radius;
      const y = -Math.cos(ang) * radius;
      const d = Math.hypot(x - home.x, y - home.y);
      if ((!best || d < best.d) && inkInside(x, y, w, f, rr, s.a0, s.span)) best = { x, y, d };
    }
  }
  return best ? { dx: best.x, dy: best.y, text } : null;
}

/** The largest number of characters of the name, from none up, that `s` can carry at size `f` with the rest of its label; `-1` for none. */
function longestCut(s: InsideSlice, f: number, rr: number): number {
  let lo = -1;
  let hi = s.nameLen - 1;
  while (lo < hi) {
    const mid = Math.ceil((lo + hi) / 2);
    if (place(s, s.label(mid), f, rr)) lo = mid;
    else hi = mid - 1;
  }
  return lo;
}

/**
 * Every inside label of a pie: ONE size for all, and where each goes.
 *
 * In the order a label is helped: it is moved within its wedge if that makes its
 * ink lie inside it; the one size is made smaller, a half point at a time, down to
 * `floor` and no further than the old chord rule took it (`fsStart`); a label
 * that does not fit at the floor goes OUTSIDE in the ordinary outside style
 * when the whole label fits there (`outsideHolds`); and only a label for which
 * neither will do keeps its place with its NAME cut and an ellipsis — the number
 * is never what is cut.
 */
export function planInside(slices: (InsideSlice | null)[], rr: number, fsStart: number, floor: number): InsidePlan {
  const whole = (s: InsideSlice, f: number) => place(s, s.label(null), f, rr);
  const stays = slices.map((s) => !!s && (whole(s, floor) !== null || !s.outsideHolds));
  const cut = slices.map((s, i) => !!s && stays[i] && whole(s, floor) === null);
  let fs = fsStart;
  while (fs > floor && slices.some((s, i) => s && stays[i] && !cut[i] && !whole(s, fs))) fs -= 0.5;
  fs = Math.max(fs, floor);
  const at = slices.map((s, i): InsidePlace | null => {
    if (!s || !stays[i]) return null;
    if (!cut[i]) return whole(s, fs);
    const keep = longestCut(s, fs, rr);
    return keep >= 0 ? place(s, s.label(keep), fs, rr) : null;
  });
  return { fs, at };
}
