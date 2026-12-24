/**
 * Choosing and reading the members of a chart's group.
 */
import { loadedValue } from "./office-proxy-read";
import { supports } from "./host-support";
import { groupReadRefused } from "./host-run";

/**
 * Which handles `addGroup` may be given — or none, meaning do not group.
 *
 * A shape proxy carries its PARENT's object path, and that is the whole
 * problem. `freshMembers` comes out of `collections[k].items`, whose parent is
 * the slide handle the re-read sync resolved — so Office.js has since rewritten
 * that path to `slides.getItem(id)`, which PowerPoint on the web refuses for a
 * slide this run added. `it.created` carries the same wound for the same
 * reason: those proxies were made in the drawing batches, off a handle that has
 * been resolved since.
 *
 * A real host listed the statements it refused, which is how the shape of it is
 * known at all:
 *
 *   var itemOrNullObject = slides.getItemOrNullObject(...);   // fresh
 *   var slide            = slides.getItem(...);               // rewritten
 *   var shapes1          = slide.shapes;
 *   var shape            = shapes1.getItem(...);              // refused, 5010
 *
 * Only an ID may cross a sync. Where every member can be named, they are
 * re-resolved off a handle taken in the grouping batch and grouping is safe.
 * Where they cannot, the answer is to group NOTHING — because handing a refused
 * handle to `addGroup` does not merely fail to group, it throws, and the throw
 * takes the batch's tagging with it. Five charts in one run lost their group
 * AND their config that way, where grouping nothing loses at most one chart's.
 *
 * "WHERE THEY CANNOT" MEANS THE MEMBER LIST IT IS GIVEN. Since 2026-08-19 the
 * caller may hand over a SUBSET of the chart — the shapes the host was willing
 * to name — and this function groups that subset like any other list, because
 * every id in it is one the host has just answered for. What it will not do is
 * silently drop a member of the list it was given; see the comment on that
 * branch for why the two decisions differ.
 *
 * THAT COMPARISON USED TO END "…than an ungrouped chart that is still
 * re-editable", and the archive refutes the second half: an ungrouped chart
 * keeps its config about one time in three, not as a rule (97 charts on an
 * established slide, 96 grouped; 84 on a freshly added one, 1 grouped —
 * `npm run rounds`). **The freshly-added half of that is SUPERSEDED as of
 * 2026-08-25: it is 36 of 36.** The comparison it supports still holds, because
 * it is about grouped versus ungrouped, not about which slide.
 * Grouping nothing is still the better of the two, because a
 * throw costs every chart in the batch rather than one, but it is a choice
 * between two losses and not a safe fallback. The way out is upstream: the
 * members cannot be named because the slide was added by this run, and that is
 * where a fix belongs. See `docs/BACKLOG.md`.
 *
 * The one case that may still use `created`: a chart that never asked for a
 * refresh. Nothing has been re-resolved behind it, so `created` is the only
 * handle there has ever been — the small-chart path that has always worked.
 */
export type GroupMembers = { use: "ids"; ids: string[] } | { use: "created" } | { use: "none" };

export function chooseGroupMembers(o: {
  /** Ids read off the re-read members, or undefined when the re-read produced nothing. */
  refreshedIds?: (string | undefined)[];
  askedForRefresh: boolean;
}): GroupMembers {
  if (o.refreshedIds) {
    const named = o.refreshedIds.filter((id): id is string => typeof id === "string" && !!id);
    // Every member or none — and this is NOT the rule the matcher above now
    // applies, which is worth a sentence because they look like the same
    // decision.
    //
    // The matcher groups a subset the host named, on the owner's call of
    // 2026-08-19: stranding a few shapes beats losing the chart's config. It can
    // afford that because it knows both numbers — 20 matched of 24 drawn — so it
    // knows the group will still BE the chart.
    //
    // This function is handed the re-read's members and nothing else. `["a",
    // undefined]` could be two of a two-shape chart or two of twenty-four; there
    // is no `created.length` here to say. Grouping the named ones would
    // therefore be a trade made blind, and the bad end of it — a group holding
    // one shape while twenty-three sit loose around it — is a chart whose drag
    // moves a label. So it declines, and the caller that CAN see both numbers is
    // the one that takes the trade.
    return named.length === o.refreshedIds.length && named.length > 0 ? { use: "ids", ids: named } : { use: "none" };
  }
  // Asked for a refresh and did not get one. That is the answer of a host which
  // has just refused to list the slide's shapes at all — this one answered
  // `shapes-items-count-honest` with `short-0`, twenty-four drawn and none
  // reported — and it is exactly the host that will refuse `created` too.
  //
  // FALLING BACK TO `created` HERE WAS TRIED ON 2026-08-16 AND IS WRONG, twice
  // over. Every groupable chart now asks for the refresh, so it seemed only fair
  // that a small chart whose proxies never crossed a sync should drop back to
  // what it used before rather than be made worse by asking.
  //
  // It cannot work, and it would hurt if it did. **The re-read itself costs a
  // sync**, so by the time `addGroup` runs those proxies are a sync old and this
  // host rejects them anyway — `strictGroup` in the fake models exactly that,
  // and it is not a modelling artifact: on the real host a single-batch chart
  // grouping through same-sync creation proxies succeeded 49 times in 204.
  //
  // And a doomed attempt is worse than none. A refused `addGroup` does not just
  // fail — it takes the tag with it: `target.tags` comes back undefined 155
  // times out of 155 across the archive, every one immediately after a 5010
  // group. An ungrouped chart still gets a tag write attempted; a failed group
  // loses the group AND the tag. So declining is strictly better than trying.
  return o.askedForRefresh ? { use: "none" } : { use: "created" };
}

/**
 * Queue the reads an ungrouped chart's loose part is resolved for: that the host
 * answers for it at all, and the name and size `tryInPlaceUpdate` compares with
 * the scene before it writes — the loose-chart counterpart of what
 * `queueGroupMembers` loads for a group's members.
 *
 * The `type` is read so a placeholder a forged parts list names is never taken for a part (`drawnByEngine`).
 *
 * The `left` and `top` are read for the in-place update, which writes a part's geometry.
 * A property no load named is `PropertyNotLoaded` on the proxy that did not load it.
 *
 * ONE load, with `id` first: that is the whole of what `queueNullCheck` asks
 * for, so `isNullObject` populates exactly as it did, and a host that answers a
 * request answers it whole rather than one property list at a time.
 */
export function queuePartReads(part: PowerPoint.Shape): void {
  part.load("id,name,left,top,width,height,type");
}

/**
 * Queue a read of a shape's group members, or nothing if it has no group.
 *
 * WHY THIS EXISTS. A grouped chart carries no CHART_PARTS_TAG — correctly, since
 * its shapes live inside the group and are deleted with it — so the in-place
 * update refused every grouped chart for want of a parts list. On this host
 * grouping nearly always succeeds (18 of 21 charts in round 142), which is why
 * the feature had never run once in 117 archived rounds.
 *
 * office-js#3014 says grouped sub-shapes "cannot be reached". THAT NOTE IS FROM
 * 2022 AND IS OUT OF DATE: `ShapeGroup.shapes` is a `ShapeScopedCollection` in
 * the current type definitions, reachable through `shape.group` at PowerPointApi
 * 1.8 — the set this project already requires for `getImageAsBase64`.
 *
 * BEST-EFFORT AND SILENT. A shape that is not grouped has no `group`, and on a
 * host that has not implemented it the property access itself can throw
 * synchronously. Either way the answer is "no members", and the caller falls
 * back to the redraw it has always done. This can only ADD updates that were
 * previously refused; it can never make one that used to work stop working.
 */
export function queueGroupMembers(shape: PowerPoint.Shape): PowerPoint.ShapeScopedCollection | undefined {
  if (!supports("1.8")) return undefined;
  // Asked once per session, not once per round. The refusal is a fact about
  // the host, and repeating a question it has already answered costs an
  // exception inside somebody else's batch.
  if (groupReadRefused) return undefined;
  try {
    const members = (shape as unknown as { group?: { shapes?: PowerPoint.ShapeScopedCollection } }).group?.shapes;
    if (!members) return undefined;
    // The ids, in the group's own order — which is drawing order, the same
    // order the parts tag records. And the names and sizes, because that order
    // is an assumption a person can break from inside the group (Bring to Front
    // on one child) and the group can be resized, and both are checked against
    // the scene before anything is written: see `checkShapesAgainstScene`.
    members.load("items/id,items/name,items/width,items/height");
    return members;
  } catch {
    return undefined;
  }
}

/**
 * May the positional guess be trusted — does its pick name any shape of ours?
 *
 * THE GUESS HAS BEEN OBSERVED PICKING ANOTHER CHART'S SHAPES ENTIRELY. Round
 * 179, the first round after the ids were traced, verbatim:
 *
 *     mine  ["35","36","37","38","39","40","41"]
 *     chose ["27","28","29","30","31","32","33"]
 *
 * Zero overlap — not a near miss, a different chart's seven shapes, taken
 * because the host's listing was one grouping-event stale and its tail named the
 * chart drawn before this one.
 *
 * That round threw: 27-33 had already been absorbed into their own group, so
 * every `getItemOrNullObject` returned a null object and `addGroup` refused the
 * lot. **The same guess on shapes that are still LOOSE would SUCCEED** — it
 * would group another chart's shapes under this chart's name and write them into
 * its parts tag, silently, with nothing thrown and nothing traced.
 *
 * REFUSING IS STRICTLY BETTER THAN GUESSING WRONG. An ungrouped chart keeps its
 * own shapes and loses its group — a known, measured, recoverable state this
 * project has instrumented for months. A wrongly grouped one takes another chart
 * apart, claims its shapes, and reports success.
 *
 * NARROW ON PURPOSE. `false` only when we HAVE ids of our own and the pick
 * contains none of them. When the host would not read any id back, `mine` is all
 * nulls, there is nothing to compare, and the positional rule stays the honest
 * last resort it was written to be — which is the case it was added for.
 */
export function positionalGuessNamesOurs(mine: (string | null)[], chose: (string | null)[]): boolean {
  const own = new Set(mine.filter((id) => id != null).map(String));
  if (!own.size) return true;
  return chose.some((id) => id != null && own.has(String(id)));
}

/**
 * The group's members as shapes, in drawing order, the chart's own anchor first.
 *
 * The mapping the update path uses is positional: node 0 is the anchor, and the
 * remaining nodes line up with the parts in drawing order. A group contains the
 * anchor as its first member, so it stays in: the group itself is never node 0.
 *
 * Returns an empty array on anything unexpected. The caller's existing
 * one-for-one check (`prev.nodes.length !== parts.length + 1`) is what makes
 * that safe: a group that does not line up with the scene is refused exactly as
 * a short parts tag already is, so a wrong mapping cannot reach the writer.
 */
export function groupMembersInOrder(members: PowerPoint.ShapeScopedCollection | undefined): PowerPoint.Shape[] {
  const items = members ? loadedValue(() => members.items) : undefined;
  if (!Array.isArray(items) || items.length < 2) return [];
  // THE FIRST MEMBER IS THE ANCHOR — returned, not dropped.
  //
  // It used to be sliced off here, which left the caller using the GROUP as
  // node 0. Round 145 caught it on the host: a title edit changes node 0 alone,
  // and the write went to the group, which has `fill` and `lineFormat` but no
  // `textFrame` — `InvalidArgument | errorLocation=Shape.textFrame`, three
  // times, every one of them `changed 1 of 24`. Nodes 1..n were right the whole
  // time, so only an edit that touched node 0 could show it.
  //
  // The first version filtered by the TAGGED SHAPE'S id and removed nothing,
  // because for a grouped chart the tagged shape IS THE GROUP and a group is
  // never among its own members. Round 143 said so in five of five cases —
  // parts 25 against nodes 24, parts 17 against nodes 16, off by exactly one
  // every time — and the one-for-one guard refused every one of them.
  //
  // Nothing at update time records WHICH member is the anchor: the parts tag
  // that would have said so is exactly what a grouped chart does not carry. So
  // position is the only answer available, and it is the same assumption the
  // parts tag itself is built on — `ungroupedFallback` takes `created.slice(1)`
  // and the tag "lists the rest in drawing order".
  //
  // THE DOCUMENTATION DOES NOT GUARANTEE THE ORDER. Checked 2026-08-21: the
  // `PowerPoint.ShapeGroup` reference describes `shapes` only as "the collection
  // of Shape objects in the group" and says nothing about ordering. What the
  // assumption actually rests on is the classic Office object model, where a
  // shape's index in a Shapes collection IS its z-order position (index 1 is the
  // backmost) — and the anchor is drawn first, so it is at the back. Consistent,
  // but inferred rather than promised.
  //
  // THE LEAD THAT WOULD RETIRE IT: `Shape.creationId` (PowerPointApi 1.10) is a
  // durable per-shape identifier. Recording creation ids at draw time would make
  // the mapping explicit and ordering irrelevant. Not done here — this host is
  // gated at 1.8 for the paths that reach this code.
  //
  // THAT ASSUMPTION IS NOT PROVEN ON THE HOST, and it is worth saying plainly:
  // if `ShapeGroup.shapes` ever answered in some other order, the mapping would
  // be wrong rather than absent, and a wrong mapping writes a scrambled chart
  // instead of refusing.
  //
  // THIS PARAGRAPH USED TO CALL THAT SURVIVABLE, on two grounds, and neither
  // held for the case that matters. The one-for-one count guard refuses a group
  // that is the wrong LENGTH, and a reorder keeps the length: select one child,
  // Bring to Front, and every member after its old slot is off by one with the
  // count intact. And the self-test battery edits charts and checks the result,
  // but no scenario reorders a shape, so it could not fail on one. The write
  // landed bar geometry on text boxes and label strings on bars, traced
  // `updated only the shapes that changed`, and every later edit renamed more of
  // them.
  //
  // What makes the assumption survivable is that the shapes carry the evidence:
  // a chart drawn live names every shape for its node, so `tryInPlaceUpdate`
  // reads the names back and refuses a group in which two have traded places
  // (`checkShapesAgainstScene`). The mapping is still positional; it is now
  // positional AND verified — wherever the shapes are named. A chart the deck
  // builder inserted has default names until its first redraw, and for that edit
  // the order is trusted exactly as it always was.
  return items;
}
