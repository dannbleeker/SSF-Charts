/**
 * What the host says about a live shape's box, kept as evidence rather than trusted.
 */
import type { Scene } from "../core/scene";
import type { EditTarget, InsertOptions } from "./render-types";
import {
  groupScaleOfScene,
  type SceneUpdatePlan,
  type LiveScale,
  type LiveShape,
  measureGroup,
  memberSizesRead,
} from "../core/scene-diff";
import { errorText } from "./office-error-text";
import { loadedValue } from "./office-proxy-read";
import type { Spot } from "./scene-tags";

/**
 * What `tryInPlaceUpdate` learned about the chart on the slide on its way to saying no, handed to the caller that owns the redraw.
 * `prev` is the scene the stored config draws (vouched for by the fingerprint); `scale` is how far the person has stretched the
 * shapes since. Each is absent unless the function got that far and the shapes said so; absent means no evidence, and the redraw
 * is drawn at the size the config gives it.
 */
export interface SeenOnTheSlide {
  prev?: Scene;
  scale?: LiveScale;
  /** How far the group's corner has moved because a part that held it (the title, say) was deleted by hand. That is no drag. */
  cornerLost?: { x: number; y: number };
  /** What the host handed back for the shapes this decision rests on: see `hostEvidence`. */
  host?: HostEvidence;
  /**
   * Set the moment an in-place write is QUEUED, before the first sync that carries it, and never unset: from here the chart on the
   * slide may be part-way between two scenes, whatever the update then says. A host that runs a batch and never answers has still
   * run it, so "the write failed" is no evidence that nothing was written. See `half-write.ts`.
   */
  writing?: WriteStarted;
}

/** Everything the settle needs to tell what an in-place write that stopped part-way left behind. */
export interface WriteStarted {
  it: { scene: Scene; target: EditTarget; opts?: InsertOptions };
  /** The scene the chart was drawn from before this write. */
  prev: Scene;
  /** The nodes written, with the groups of each. */
  plan: SceneUpdatePlan;
  dx: number;
  dy: number;
  opts: InsertOptions;
  /** The config and scene tags as the chart held them before the write. */
  was: { config?: string; scene?: string };
  /** The chart was already not at its stored scene (a half-written one an earlier update left), so "old" is not a state to return to. */
  healing: boolean;
  /** A repair the host answered has written every node whose change no read can see (`changesUnseen`). */
  unseenWritten?: boolean;
  /** The corner the origin tag is measured from may have moved. */
  cornerMayMove: boolean;
  /**
   * The new scene puts the corner somewhere else, or the one on record is not to be believed (`healing`): the mark of a write under way
   * stays until the origin tag is written, or a write that stops between the two leaves a chart that reads its own edit as a drag.
   */
  marksCorner: boolean;
  /** The shape the mark of this write names, written with it (`withSpotFirst`). Undefined when no box is written. */
  spot: Spot | undefined;
  /** What stopped the write: the error of the sync that failed, when it threw. */
  failure?: unknown;
}

/**
 * A property exactly as the host handed it back, in a form a trace carries: the number itself, `"undefined"`,
 * `string:<first 24 characters>`, or `threw <code>` for a read that raised. Raw because `loadedValue` collapses all of these to
 * "the host did not say", which hides whether a host never loads a name, loads `undefined`, or answers a name no node has.
 */
export function rawRead(read: () => unknown): number | string {
  try {
    const v = read();
    if (typeof v === "number") return Number.isFinite(v) ? Math.round(v * 100) / 100 : String(v);
    if (typeof v === "string") return `string:${v.slice(0, 24)}`;
    return v === undefined ? "undefined" : typeof v;
  } catch (err) {
    const code = (err as { code?: unknown } | null)?.code;
    return `threw ${typeof code === "string" ? code : (/code=(\w+)/.exec(errorText(err))?.[1] ?? "Error")}`;
  }
}

/** One shape's name, width and height as `rawRead` reports them. */
export interface RawShape {
  name: number | string;
  width: number | string;
  height: number | string;
}

/**
 * What the host said about the shapes an in-place decision rests on, carried on the update's trace lines.
 *
 * - `first` and `group` are raw readings of the first member (node 0) and, for a grouped chart, the group itself.
 * - `answered` is how many of the `of` shapes gave a name, a width and a height.
 * - `ids` is whether the members' ids ascend in the order the host listed them. Nodes map to shapes by position and a Bring to
 *   Front moves a child to the end without changing its id, so ascending is what an un-reordered chart would show IF the host
 *   numbers shapes in draw order. That premise is unverified, so this is recorded and not acted on.
 * - `drawn`, `live` and `ratio` are the group-size detector's measurement (`measureGroup`): the box the scene would draw, the box
 *   the group has, and the second over the first (1 on an unresized chart).
 */
export interface HostEvidence {
  first: RawShape;
  group?: RawShape;
  answered: { of: number; names: number; widths: number; heights: number };
  ids: "ascending" | "not ascending" | "unread";
  drawn?: [number, number] | null;
  live?: [number, number] | null;
  ratio?: [number, number] | null;
}

/** A shape's width and height as loaded; a side the host did not answer is absent. */
export function liveBox(shape: PowerPoint.Shape): { width?: number; height?: number } {
  return { width: loadedValue(() => shape.width), height: loadedValue(() => shape.height) };
}

/**
 * The group's own box as a hand-resize reading, for a host whose members said nothing about their size and for no other host.
 * A box cannot tell a resize from one dragged bar and the members can, so this abstains as soon as ANY member (text boxes and
 * ellipses as much as rects) gave a size: whether a host answers is a fact about the host, not the node kind. (Gating on rect
 * sizes only would have consulted the box for scenes with no rect, on a host measured to answer every member's size.)
 * `group` is the tagged shape when it IS the group, absent for a loose set of shapes. `hostEvidence` records the box either way.
 */
export function groupScaleIfMembersSilent(
  prev: Scene,
  group: PowerPoint.Shape | undefined,
  live: readonly LiveShape[],
): LiveScale | null {
  return group && memberSizesRead(live) === 0 ? groupScaleOfScene(prev, liveBox(group)) : null;
}

/** One shape's name, width and height, raw. */
export function rawShape(s: PowerPoint.Shape): RawShape {
  return { name: rawRead(() => s.name), width: rawRead(() => s.width), height: rawRead(() => s.height) };
}

export function hostEvidence(
  prev: Scene,
  group: PowerPoint.Shape | undefined,
  shapes: readonly PowerPoint.Shape[],
): HostEvidence {
  const count = (read: (s: PowerPoint.Shape) => unknown, ok: (v: unknown) => boolean) =>
    shapes.filter((s) => ok(loadedValue(() => read(s)))).length;
  // The trailing integer of each id (the host's are plain numbers); an id with none reads as NaN, which is "unread".
  const ids = shapes.map((s) => Number(/(\d+)$/.exec(String(loadedValue(() => s.id) ?? ""))?.[1]));
  const thousandth = (n: number) => Math.round(n * 1000) / 1000;
  const pair = (a: number | undefined, b: number | undefined): [number, number] | null =>
    Number.isFinite(a) && Number.isFinite(b) ? [thousandth(a as number), thousandth(b as number)] : null;
  const live = group && liveBox(group);
  const m = live && measureGroup(prev, live);
  return {
    first: rawShape(shapes[0]),
    ...(group ? { group: rawShape(group) } : {}),
    answered: {
      of: shapes.length,
      names: count(
        (s) => s.name,
        (v) => typeof v === "string" && v !== "",
      ),
      widths: count((s) => s.width, Number.isFinite),
      heights: count((s) => s.height, Number.isFinite),
    },
    ids: ids.some(Number.isNaN)
      ? "unread"
      : ids.every((id, i) => i === 0 || id > ids[i - 1])
        ? "ascending"
        : "not ascending",
    ...(m && live
      ? {
          drawn: m.drawn ? pair(m.drawn.width, m.drawn.height) : null,
          live: pair(live.width, live.height),
          ratio: m.ratio ? pair(m.ratio.x, m.ratio.y) : null,
        }
      : {}),
  };
}
