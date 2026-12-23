import { polar, textWidth } from "../scene";

/** How much of a label's ink is held clear of its wedge's edges, in points. */
const MARGIN = 1;
/** A label's ink, in multiples of its size: above and below the line through the middle of its box (as `pie-labels` has it). */
const INK_UP = 0.44;
const INK_DOWN = 0.57;
const STEP = 3;
/** The share of the labels that may not fit inside at the readable size before all of them go outside. */
const OUT_SHARE = 0.5;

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
  /** Whether it would fit outside the ring at the readable size, the size a crowd of outside labels is squeezed to before a name is cut. */
  outsideReadable: boolean;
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

/** `find`, asked once for each question: the same one is asked again by each plan a pie tries. */
function place(s: InsideSlice, text: string, f: number, rr: number): InsidePlace | null {
  const key = `${rr}|${f}|${text}`;
  let seen = placed.get(s);
  if (!seen) placed.set(s, (seen = new Map()));
  if (!seen.has(key)) seen.set(key, find(s, text, f, rr));
  return seen.get(key)!;
}

/** What `place` has answered, by slice. */
const placed = new WeakMap<InsideSlice, Map<string, InsidePlace | null>>();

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
function find(s: InsideSlice, text: string, f: number, rr: number): InsidePlace | null {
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

/** Which slices keep an inside label, which of those are cut, and the one size they share. */
function settle(
  slices: (InsideSlice | null)[],
  rr: number,
  fsStart: number,
  floor: number,
  stays: boolean[],
): InsidePlan {
  const whole = (s: InsideSlice, f: number) => place(s, s.label(null), f, rr);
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

/**
 * Of the slices that keep an inside label, the ones that go OUTSIDE instead because the label would be drawn smaller
 * than `readable` inside, where the whole label fits outside.
 *
 * A label that does not fit its wedge at `readable` goes out. And where MORE THAN `OUT_SHARE` of the labels that
 * have a wedge to go in do not fit, they all go out: a pie with a few large names inside and many outside, picked
 * by whether each happens to fit, reads as a mistake, and one whose names are all in one place reads as a choice.
 * A label with no room outside stays where it is.
 */
function movedOut(
  slices: (InsideSlice | null)[],
  rr: number,
  readable: number,
  stays: boolean[],
  held: ReadonlySet<number>,
): boolean[] {
  const fits = slices.map((s, i) => !!s && stays[i] && place(s, s.label(null), readable, rr) !== null);
  const wanting = slices.filter((s, i) => s && stays[i]).length;
  const failing = slices.filter((s, i) => s && stays[i] && !fits[i]).length;
  const all = failing > wanting * OUT_SHARE;
  return slices.map((s, i) => !!s && stays[i] && s.outsideReadable && !held.has(i) && (all || !fits[i]));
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
 *
 * ABOVE ALL of that stands `readable`: where the size would come out under it,
 * the labels that cannot be that size inside go outside first (`movedOut`), and
 * the rest are drawn no smaller than it. A pie whose labels are at `readable` or
 * more is planned exactly as it was. `held` are slices that stay inside whatever
 * the above says (outside was tried and had no room for them), and with `spare` the
 * others are not taken outside because of them: they share the one size, which may then be under `readable`.
 */
export function planInside(
  slices: (InsideSlice | null)[],
  rr: number,
  fsStart: number,
  floor: number,
  readable: number = floor,
  held: ReadonlySet<number> = new Set(),
  spare = false,
): InsidePlan {
  const whole = (s: InsideSlice, f: number) => place(s, s.label(null), f, rr);
  const stays = slices.map((s) => !!s && (whole(s, floor) !== null || !s.outsideHolds));
  const old = settle(slices, rr, fsStart, floor, stays);
  if (old.fs >= readable) return old;
  const out = movedOut(slices, rr, readable, stays, held);
  const start = Math.max(fsStart, readable);
  const plan = settle(
    slices,
    rr,
    start,
    floor,
    stays.map((k, i) => k && !out[i]),
  );
  if (plan.fs >= readable || spare) return plan;
  // Labels that stay only because they have no room outside hold the one size under `readable`: every label drawn
  // under it that has the room goes out too.
  return settle(
    slices,
    rr,
    start,
    floor,
    stays.map((k, i) => k && (!slices[i]?.outsideReadable || held.has(i))),
  );
}
