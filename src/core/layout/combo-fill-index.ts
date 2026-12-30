/**
 * Which fill sits under a point: the one a line's value label has to be readable on.
 *
 * A line's point label asks "what is drawn under my centre?" once per point, and the answer used to come from
 * walking every node of the scene: a combo of 175 lines of 32 points held 14,000 nodes and spent 1.6 s of its
 * 3 s there (350 x 32: 13 s). The nodes are indexed once instead, in a spatial hash, and a node pushed since is
 * indexed when it is next asked about. The answer is the same one: of the fills that contain the point (edges
 * included), the one drawn last, which is the one on top.
 */
import { BoxHash } from "../grid";
import { contrastRatio, flatOver } from "../color";
import { tightBox } from "../collide";
import { minOf } from "../agg";
import { contrastInk, type SceneNode, type TextNode } from "../scene";

/**
 * The nodes a label's ink is measured against: a column segment, a waterfall's bar, an area's strip, a line's marker, or
 * the band a broken axis draws over them.
 */
const FILL_NAME = /^(?:(?:seg|bar|area|combo-marker)-|axis-break$)/;

/** A box spanning more than this many cells either way is kept out of the hash and scanned instead. */
const MAX_SPAN_CELLS = 48;

interface Fill {
  at: number;
  fill: string;
  x: number;
  y: number;
  w: number;
  h: number;
}

const holds = (f: Fill, x: number, y: number) => x >= f.x && x <= f.x + f.w && y >= f.y && y <= f.y + f.h;

export class FillIndex {
  private readonly hash: BoxHash<Fill>;
  private readonly cell: number;
  /** Fills too large for the hash's cells; scanned on every ask. There are none in a chart this draws. */
  private readonly wide: Fill[] = [];
  private done = 0;

  constructor(private readonly nodes: readonly SceneNode[]) {
    this.cell = cellFor(nodes);
    this.hash = new BoxHash<Fill>(this.cell);
  }

  /** The fill of the topmost fill node containing (x, y), or null. */
  fillAt(x: number, y: number): string | null {
    for (; this.done < this.nodes.length; this.done++) this.add(this.nodes[this.done], this.done);
    let top: Fill | null = null;
    const see = (f: Fill) => {
      if (holds(f, x, y) && (!top || f.at > top.at)) top = f;
      return false;
    };
    this.hash.some({ x, y, w: 0, h: 0 }, see);
    for (const f of this.wide) see(f);
    return top ? (top as Fill).fill : null;
  }

  private add(n: SceneNode, at: number): void {
    if (!isFill(n)) return;
    const f: Fill = { at, fill: n.fill as string, x: n.x, y: n.y, w: n.w, h: n.h };
    if (f.w > this.cell * MAX_SPAN_CELLS || f.h > this.cell * MAX_SPAN_CELLS) this.wide.push(f);
    else this.hash.insert(f, f);
  }
}

/**
 * A line's value label keeps the chart's ink (or its series colour), unless it stands on a column, bar, area or marker fill
 * that ink cannot be read on (under 3:1: a #0b0b0b label on a violet column was 2.30:1, 1.27:1 on the dark palette). It then
 * takes the one of those fills' own inks (`contrastInk`) that is read best on all it stands on: at an area's end that is the fill
 * and the canvas both. Where none can be read on all of it, it is the one for the ground its middle line stands on.
 */
export function inkOverFill(label: TextNode, fills: FillIndex, background: string): void {
  const b = tightBox(label);
  // Near its top and foot as well: a number across a column's top edge is half on the column.
  const under = [0.5, 0.15, 0.85].flatMap((down) =>
    [0.5, 0, 1].map((at) => {
      const fill = fills.fillAt(b.x + b.w * at, b.y + b.h * down);
      return fill && flatOver(fill, background);
    }),
  );
  const color = label.color as string;
  if (!under.some((fill) => fill && contrastRatio(color, fill) < 3)) return;
  const grounds = under.map((fill) => fill ?? background);
  const best = inkFor(grounds);
  label.color = worstOn(best, grounds) < 3 ? inkFor(grounds.slice(0, 3)) : best;
}

/** Every line's number inked for where it ended up: several passes move them after they are drawn. */
export function inkLineNumbers(nodes: readonly SceneNode[], background: string): void {
  const fills = new FillIndex(nodes);
  for (const n of nodes) if (n.kind === "text" && n.name?.startsWith("combo-label-")) inkOverFill(n, fills, background);
}

const worstOn = (ink: string, grounds: string[]) => minOf(grounds.map((g) => contrastRatio(ink, g)));

/** The one of the grounds' own inks that is read best on all of them. */
const inkFor = (grounds: string[]) =>
  grounds.map((g) => contrastInk(g, g)).reduce((a, ink) => (worstOn(ink, grounds) > worstOn(a, grounds) ? ink : a));

function isFill(n: SceneNode): n is Extract<SceneNode, { kind: "rect" }> {
  // A band of no fill, on a transparent chart, hides nothing.
  return n.kind === "rect" && FILL_NAME.test(n.name ?? "") && typeof n.fill === "string" && n.fill !== "transparent";
}

/**
 * A cell the size of a typical fill, from every fill's widest side (one pass) and the 90th percentile of an
 * evenly spaced sample of them (sorting all of a 60,000-node scene once per line was a tenth of the time), and
 * never under 1/48 of the widest (`MAX_SPAN_CELLS`), so that one wide fill does not make every cell hold the chart.
 */
function cellFor(nodes: readonly SceneNode[]): number {
  const stride = Math.max(1, Math.floor(nodes.length / 256));
  const sample: number[] = [];
  let widest = 0;
  let seen = 0;
  for (const n of nodes) {
    if (!isFill(n)) continue;
    const side = Math.max(n.w, n.h);
    if (!Number.isFinite(side)) continue;
    if (side > widest) widest = side;
    if (seen++ % stride === 0) sample.push(side);
  }
  sample.sort((a, b) => a - b);
  const typical = sample.length ? sample[Math.floor(0.9 * (sample.length - 1))] : 0;
  return Math.max(8, typical, widest / MAX_SPAN_CELLS);
}
