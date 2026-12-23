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

/**
 * What `tryInPlaceUpdate` learned about the chart on the slide on its way to
 * saying no, handed to the caller that owns the redraw.
 *
 * `prev` is the scene the stored config draws, which the fingerprint has just
 * vouched for as the scene the shapes were drawn from; `scale` is how far the
 * person has stretched those shapes since. Each is absent unless the function got
 * that far and the shapes said so. Absent is "no evidence", and the redraw is
 * then what it has always been: drawn at the size the config gives it.
 */
export interface SeenOnTheSlide {
  prev?: Scene;
  scale?: LiveScale;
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
  /** The corner the origin tag is measured from may have moved. */
  cornerMayMove: boolean;
  /** What stopped the write: the error of the sync that failed, when it threw. */
  failure?: unknown;
}

/**
 * A property exactly as the host handed it back, in a form a trace carries and a
 * reader can tell apart: the number itself, `"undefined"`, `string:<first 24
 * characters>`, or `threw <code>` for a read that raised.
 *
 * WHY THE RAW VALUE, when `loadedValue` already turns every one of those into
 * "the host did not say". That is the right thing for the product to do and the
 * wrong thing to record. The in-place update's success line said
 * `checked {names: 0, sizes: 0}`, which three different hosts produce: one whose
 * members never load a name, one whose load lands and reads `undefined`, and one
 * that answers a name the scene has no node for. They want three different fixes
 * and the line could not choose between them — and it was read, for a day, as the
 * first.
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
 * What the host said about the shapes an in-place decision rests on, carried on
 * the update's trace lines (the success line and every decline after the shapes
 * were read) so that a round answers what the host returns instead of leaving it
 * to be argued from a count.
 *
 * - `first` and `group` are raw readings of the first member (node 0) and, for a
 *   grouped chart, the group itself.
 * - `answered` is how many of the `of` shapes gave a name, a width and a height.
 * - `ids` is whether the members' ids ascend in the order the host listed them.
 *   The mapping from nodes to shapes is positional, and a Bring to Front moves a
 *   child to the end of that list without changing its id — so an ascending list
 *   is what an un-reordered chart WOULD show if this host numbers shapes in the
 *   order they were drawn. That premise has no evidence yet, which is why this is
 *   recorded and not acted on.
 * - `drawn`, `live` and `ratio` are the group-size detector's measurement
 *   (`measureGroup`): the box the scene would draw, the box the group has, and
 *   the second over the first. On an unresized chart the ratio reading 1 is the
 *   evidence that the detector is quiet on this host.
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
 * THE GROUP'S OWN BOX AS A HAND-RESIZE READING, for a host whose members said
 * nothing about their size, and for no other host.
 *
 * A box cannot tell a resize from one dragged bar, and the members can, so this
 * abstains the moment ANY member gave a size: text boxes and ellipses count as
 * much as rects, because whether a host answers is a fact about the host and not
 * about the node kind. The gate used to be "no RECT size was read" (`rectSizesRead`),
 * and a scene with no rect in it — showcase scatter #41 and #117, bubble #116 and
 * clustered #56, four of 123 — read zero on the live host, which answers every
 * member's size (29 of 29 geometry-writing updates in rounds 498, 500 and 501
 * carry `sizes: 8`). Those charts consulted a box nobody has compared with the
 * live host's, and the live effect was no longer what 0557c3e and 693c813
 * shipped. Closed here, it is nil for a host that answers sizes.
 *
 * The measurement does not wait on the gate: `hostEvidence` records the box, the
 * drawn extent and their ratio whenever the group's size was read, so the next
 * round measures the group box for scatter and bubble charts without acting on it.
 *
 * `group` is the tagged shape when it IS the group, and absent for a chart that is
 * a loose set of shapes.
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
  // The trailing integer: the host's ids are plain numbers ("27") and the fake's
  // end in one ("shape-27"). An id with none reads as NaN, which is "unread".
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
