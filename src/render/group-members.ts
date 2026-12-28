/**
 * Choosing and reading the members of a chart's group.
 */
import { loadedValue } from "./office-proxy-read";
import { supports } from "./host-support";
import { groupReadRefused } from "./host-run";

/**
 * Which handles `addGroup` may be given, or none, meaning do not group.
 *
 * A shape proxy carries its PARENT's object path. `freshMembers` comes out of `collections[k].items`, whose parent is
 * the slide handle the re-read sync resolved; Office.js has since rewritten that path to `slides.getItem(id)`, which
 * PowerPoint on the web refuses (error 5010) for a slide this run added. `it.created` has the same problem: its proxies
 * were made in the drawing batches, off a handle resolved since.
 *
 * Only an ID may cross a sync. Where every member can be named, they are re-resolved off a handle taken in the grouping
 * batch and grouping is safe. Where they cannot, group NOTHING: handing a refused handle to `addGroup` throws, and the
 * throw takes the batch's tagging with it (measured: five charts in one run lost their group AND config that way).
 *
 * The caller may hand over a SUBSET of the chart (the shapes the host was willing to name); it is grouped like any
 * other list, but a member of the list it is given is never silently dropped (see the branch below). Grouping nothing is
 * a choice between two losses, not a safe fallback; the way out is upstream, where the members cannot be named because
 * the slide was added by this run (`docs/BACKLOG.md`).
 *
 * The one case that may still use `created`: a chart that never asked for a refresh. Nothing has been re-resolved
 * behind it, so `created` is the only handle there has ever been.
 */
export type GroupMembers = { use: "ids"; ids: string[] } | { use: "created" } | { use: "none" };

export function chooseGroupMembers(o: {
  /** Ids read off the re-read members, or undefined when the re-read produced nothing. */
  refreshedIds?: (string | undefined)[];
  askedForRefresh: boolean;
}): GroupMembers {
  if (o.refreshedIds) {
    const named = o.refreshedIds.filter((id): id is string => typeof id === "string" && !!id);
    // Every member or none. The caller that groups a subset also knows how many shapes were drawn; this function sees
    // only the re-read's members (`["a", undefined]` could be two of two or two of twenty-four), so grouping the named
    // ones would be a blind trade whose bad end is a group of one shape with twenty-three loose around it. It declines.
    return named.length === o.refreshedIds.length && named.length > 0 ? { use: "ids", ids: named } : { use: "none" };
  }
  // Asked for a refresh and did not get one: the host has just refused to list the slide's shapes and will refuse
  // `created` too. Falling back to `created` is wrong: the re-read itself costs a sync, so those proxies are a sync old
  // and the host rejects them (measured: single-batch grouping through same-sync creation proxies succeeded 49 times in
  // 204), and a refused `addGroup` takes the tag write with it (measured: `target.tags` undefined 155 times out of 155
  // after a 5010 group). Declining is strictly better than trying.
  return o.askedForRefresh ? { use: "none" } : { use: "created" };
}

/**
 * Queue the reads an ungrouped chart's loose part is resolved for: that the host answers for it, and the name and size
 * `tryInPlaceUpdate` compares with the scene before it writes.
 *
 * `type` is read so a placeholder a forged parts list names is never taken for a part (`drawnByEngine`); `left` and `top`
 * are for the in-place update, which writes a part's geometry (a property no load named is `PropertyNotLoaded`). One
 * load with `id` first, which is all `queueNullCheck` asks for.
 */
export function queuePartReads(part: PowerPoint.Shape): void {
  part.load("id,name,left,top,width,height,type");
}

/**
 * Queue a read of a shape's group members, or nothing if it has no group.
 *
 * `ShapeGroup.shapes` is reachable through `shape.group` at PowerPointApi 1.8 (office-js#3014's note that grouped
 * sub-shapes cannot be reached is out of date). Best-effort and silent: an ungrouped shape has no `group`, and on a host
 * that has not implemented it the property access itself can throw synchronously; either way the answer is "no members"
 * and the caller redraws.
 */
export function queueGroupMembers(shape: PowerPoint.Shape): PowerPoint.ShapeScopedCollection | undefined {
  if (!supports("1.8")) return undefined;
  // Asked once per session: the refusal is a fact about the host, and repeating the question costs an exception inside
  // somebody else's batch.
  if (groupReadRefused) return undefined;
  try {
    const members = (shape as unknown as { group?: { shapes?: PowerPoint.ShapeScopedCollection } }).group?.shapes;
    if (!members) return undefined;
    // The ids in the group's own order (drawing order, as the parts tag records), plus names and sizes: a person can
    // break that order from inside the group (Bring to Front on one child) or resize it, and both are checked against
    // the scene before anything is written (`checkShapesAgainstScene`). Where they stand says where the frame of a chart
    // is that a write left part-way (`withStandingFrame`).
    members.load("items/id,items/name,items/left,items/top,items/width,items/height");
    return members;
  } catch {
    return undefined;
  }
}

/**
 * May the positional guess be trusted: does its pick name any shape of ours?
 *
 * The guess has been observed picking another chart's shapes entirely (zero overlap: the host's listing was one
 * grouping-event stale and its tail named the chart drawn before). On still-loose shapes that would SUCCEED and silently
 * group another chart's shapes under this chart's name, so refusing is strictly better than guessing wrong. Narrow on
 * purpose: `false` only when we HAVE ids of our own and the pick contains none; when the host would not read any id back
 * there is nothing to compare and the positional rule stays the last resort.
 */
export function positionalGuessNamesOurs(mine: (string | null)[], chose: (string | null)[]): boolean {
  const own = new Set(mine.filter((id) => id != null).map(String));
  if (!own.size) return true;
  return chose.some((id) => id != null && own.has(String(id)));
}

/**
 * The group's members as shapes, in drawing order, the chart's own anchor first.
 *
 * The update path maps positionally: node 0 is the anchor, the rest line up with the parts in drawing order. Returns an
 * empty array on anything unexpected; the caller's one-for-one check (`prev.nodes.length !== parts.length + 1`) refuses
 * a group that does not line up, so a wrong mapping cannot reach the writer.
 */
export function groupMembersInOrder(members: PowerPoint.ShapeScopedCollection | undefined): PowerPoint.Shape[] {
  const items = members ? loadedValue(() => members.items) : undefined;
  if (!Array.isArray(items) || items.length < 2) return [];
  // THE FIRST MEMBER IS THE ANCHOR, returned not dropped: the group itself is never node 0 and has no `textFrame`.
  // Nothing at update time records which member is the anchor (a grouped chart has no parts tag), so position is the
  // answer, the same assumption the parts tag is built on (`ungroupedFallback` takes `created.slice(1)`).
  // The order is inferred, not documented: the `ShapeGroup` reference says nothing about it. It rests on the classic
  // Office object model, where a shape's index is its z-order position and the anchor is drawn first. A reorder (Bring
  // to Front on one child) keeps the count, so the count guard cannot catch it; what does is that `tryInPlaceUpdate`
  // reads the names back and refuses a group in which two have traded places (`checkShapesAgainstScene`), wherever the
  // shapes are named. A chart the deck builder inserted has default names until its first redraw, and for that edit the
  // order is trusted.
  // `Shape.creationId` (PowerPointApi 1.10) would make the mapping explicit; this path is gated at 1.8.
  return items;
}
