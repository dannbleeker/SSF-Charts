/**
 * Updating charts, the answer: what an update hands back to its caller.
 *
 * The per-item answer, the targets a redraw leaves (and the shapes it left behind), the settle of config tags the
 * drawing context lost, and the binding chores after an update. Split out of `update-chart.ts`.
 */
import type { EditTarget, UpdatedTargets } from "./render-types";
import { rememberNamedShape } from "./named-shape";
import { frameOriginAt } from "./frame-origin";
import { groupAndTagAll } from "./group-tag";
import { type AnchorRef } from "./anchor-binding";
import {
  keepSettledPartsListed,
  listIsAnothers,
  LEFT_BEHIND_UNKNOWN,
  unlistedLoose,
  unlistedOldShapes,
} from "./parts-list-kept";
import { type ChartBox, settleUntaggedCharts } from "./settle";
import { type ResolvedChart, type UpdateItem } from "./update-resolve";
import { watchForLateCopies } from "./shape-sweep";

/**
 * What an update hands back for a chart whose group-and-tag step produced no
 * target at all — three different situations that look identical from here.
 *
 * Extracted because getting one of the three wrong is invisible in a green
 * suite and expensive on a real host, and because the state that produces it
 * needs four simultaneous host failures to reproduce end-to-end. The rule is
 * pure; it should be checkable without a PowerPoint.
 *
 * - **Drew, then lost its identity.** `groupAndTagAll` could not group it,
 *   could not tag it, and could not even read an id back — a real PowerPoint
 *   did all three in one scenario on 2026-08-06, ending `reading back where the
 *   charts landed | InvalidParam passed to GetItem(id)`. The chart is on the
 *   slide and carries no config, so it is `no-config`: THERE, but not
 *   re-openable. This case used to return the target bare, and that hole is why
 *   the settle pass never ran on that host — `lost` stayed undefined, the
 *   `no-config` filter matched nothing, and `settleUntaggedCharts` returned
 *   before it could even trace. Five "tagging failed" events in one run and not
 *   one settle attempt, which from outside looked exactly like a settle that
 *   had tried and failed. Two entirely different bugs; only one was real.
 * - **Wrecked before it drew.** A stop broke in after the delete committed, so
 *   the shapes are gone and the old `shapeId` names something deleted:
 *   `unknown-shape`. Returning it bare was the original trap — the pane kept it
 *   as the live edit target, printed "Done." in green, and the next push
 *   resolved a dead id and told the user their chart was gone.
 * - **Neither.** A stop broke in BEFORE the delete committed. The chart still
 *   has its shapes and its old target is still true, so it comes back untouched.
 */
export function targetWithNoTagResult(old: EditTarget, o: { drew: boolean; wrecked: boolean }): EditTarget {
  if (o.wrecked && !o.drew) return { ...old, lost: "unknown-shape" };
  if (o.drew) return { ...old, lost: "no-config" };
  return old;
}

/**
 * `targets` with the per-chart answer attached — see `UpdatedTargets`.
 *
 * `touchedAs` maps an index in `targets` to the index of the chart asked about
 * that it answers for, and holds ONLY the charts this call touched: the rest stay
 * `null`. Built from the call's own bookkeeping rather than read back off the
 * targets, because a target cannot say it: the one a Stop left alone and the one
 * an in-place edit returned are the same object.
 */
export function withPerItemAnswer(
  targets: EditTarget[],
  touchedAs: Map<number, number>,
  asked: number,
  unproven: ReadonlySet<number> = new Set(),
  noConfig: ReadonlySet<number> = new Set(),
): UpdatedTargets {
  const perItem = Array.from({ length: asked }, (): EditTarget | null => null);
  for (const [i, k] of touchedAs) perItem[k] = targets[i] ?? null;
  Object.defineProperty(targets, "unconfirmed", { value: [...unproven].sort((a, b) => a - b) });
  Object.defineProperty(targets, "settingsGone", { value: [...noConfig].sort((a, b) => a - b) });
  return Object.defineProperty(targets, "perItem", { value: perItem }) as UpdatedTargets;
}

/**
 * The charts an update drew whose config tag did not land, as the settle pass
 * wants them — keyed by their index in `updated`.
 *
 * Same contract as the insert path: charts whose config tag the drawing context
 * could not write, settled and tagged from a fresh one afterwards. This is the
 * path `same scale across the deck` drives, and the one that reported "3 of 8
 * charts carry the shared scale" on a real host.
 */
export function chartsToSettle(
  updated: EditTarget[],
  planned: (string | undefined)[],
  untargeted: Set<number>,
  drawn: Map<number, ChartBox>,
): {
  key: string;
  slideId: string;
  tagData: string;
  shapeId?: string;
  box?: ChartBox;
}[] {
  return (
    updated
      // `planned`, not `items` — the two are different index spaces the moment a
      // single item is filtered out, and mixing them tagged the wrong chart.
      .map((t, i) => ({ t, i, tagData: planned[i] }))
      .filter(({ t, tagData }) => t.lost === "no-config" && tagData)
      .map(({ t, i, tagData }) => ({
        key: String(i),
        slideId: t.slideId,
        tagData: tagData!,
        // Omitted for a chart whose new shapes were never read back: its
        // `shapeId` names the shape THIS call deleted. Handing that to the settle
        // buys a guaranteed failure on a dead id in place of the collection
        // search that is the only thing left with a chance.
        shapeId: untargeted.has(i) ? undefined : t.shapeId,
        // With no id the name search has only where the chart was drawn to tell it from a table beside it.
        box: untargeted.has(i) ? drawn.get(i) : undefined,
      }))
  );
}

/**
 * What the old chart (and the new one's loose shapes) left on the slide after a redraw, as fields of the answer.
 * ONE place for every return of `updatedTargetsFor`: the branch whose new shape could not be read back used to return
 * before these were worked out, so an old chart that stayed under its redraw was never named. See `parts-list-kept.ts`.
 */
function leftoversOf(c: {
  it: UpdateItem;
  old: ResolvedChart["old"];
  wasConfig: ResolvedChart["wasConfig"];
  ri: number | undefined;
  tagged: Awaited<ReturnType<typeof groupAndTagAll>>;
  keptOld: number | undefined;
  notRemoved: number | undefined;
  /** The listed ids that provably belong to another chart (`ResolvedChart.another`). */
  another: ReadonlySet<string>;
  /** The delete's verifying listing was short: whether the old chart is gone is not known. */
  unverified: boolean;
  /** What the host's refused picture left on the slide (`pictureLeftover`). */
  pictureLeft: number | "unknown" | undefined;
  /** The chart was handed a picture and drawn as shapes. */
  pictureRefused: boolean;
}): Partial<EditTarget> {
  const { it, old, wasConfig, ri, tagged, keptOld, notRemoved } = c;
  // Redrawn, and an ungrouped chart with no list of parts: only its anchor could be deleted.
  // A delete that was not verified (the listing behind it was short) may not have happened at all: the old chart may still be on the
  // slide, and a number counted on the assumption that it did is not known to be right. Said once, as "may still be there".
  const estimated =
    ri === undefined || c.unverified ? undefined : unlistedOldShapes({ target: it.target, old, config: wasConfig });
  // The old chart's own loose shapes (a group that held only a subset) are not on any list: the target it was
  // handed carries how many there were, and the redraw replaced the group and nothing else. A chart that was
  // never grouped carries a count too, but those shapes ARE on its list, so `unlistedLoose` gives 0 for it.
  const loose = ri === undefined ? 0 : unlistedLoose(it.target);
  const leftKept = (ri === undefined || c.unverified ? 0 : (keptOld ?? 0)) + loose;
  // The estimate stands in for a list the chart does not have. When the slide's own listing counted old shapes the
  // list named and the redraw left (`leftKept`), those ARE the shapes the estimate guesses at (a redraw that failed
  // before the delete lands leaves them all): saying both made the pane sum them and report twice what is there.
  const leftBehind = leftKept ? undefined : estimated;
  // Redrawn, and the list it carried was another chart's (a Ctrl+D copy's): its own other shapes were never listed, so none
  // was taken and none can be counted. Said as "some may still be on the slide", with no number.
  const listIsNotItsOwn = ri !== undefined && (c.unverified || listIsAnothers(it.target.partIds, c.another));
  const newTag = ri === undefined ? undefined : tagged[ri];
  const newLoose = newTag?.loose;
  return {
    ...(typeof leftBehind === "number" ? { leftBehind } : {}),
    ...(leftKept ? { leftKept } : {}),
    ...(leftBehind === LEFT_BEHIND_UNKNOWN || listIsNotItsOwn ? { leftBehindUnknown: true as const } : {}),
    ...(ri !== undefined && c.unverified ? { oldUnconfirmed: true as const } : {}),
    // The new chart's own shapes the group did not take: the same sentence the insert says.
    ...(newLoose ? { looseShapes: newLoose } : {}),
    ...(newLoose && newTag?.looseUngrouped ? { looseUngrouped: true as const } : {}),
    // The old chart is still on the slide under this one: the delete was ignored.
    ...(notRemoved ? { oldNotRemoved: notRemoved } : {}),
    ...(c.pictureLeft === "unknown" ? { pictureLeftUnknown: true as const } : {}),
    ...(typeof c.pictureLeft === "number" && c.pictureLeft > 0 ? { pictureLeft: c.pictureLeft } : {}),
    ...(c.pictureRefused ? { pictureRefused: true as const } : {}),
  };
}

/**
 * Step 6 of an update: the NEW target of every chart that survived the resolve,
 * in `alive` order, with the bookkeeping the settle and the per-item answer need.
 */
export function updatedTargetsFor(
  alive: ResolvedChart[],
  tagged: Awaited<ReturnType<typeof groupAndTagAll>>,
  run: {
    placed: Map<number, number>;
    wrecked: Set<number>;
    landedInPlace: Set<number>;
    movedInPlace: Map<number, EditTarget>;
    keptSize: Map<number, { width: number; height: number }>;
    /** Each returned target's own `tagData`, in the SAME index space as the result. */
    planned: (string | undefined)[];
    /** Which chart ASKED about each returned target answers for. */
    touchedAs: Map<number, number>;
    /** Charts that reached the slide and came back with NO tagged target. */
    untargeted: Set<number>;
    /** Charts whose config tag add was accepted but never confirmed, so not refused (see `afterSettle`). */
    unconfirmed: Set<number>;
    /** How many shapes of each chart's old drawing the delete left on the slide. */
    notRemoved: Map<number, number>;
    /** How many shapes of each chart's parts list the update kept (not provably its own) and that are still there. */
    keptOld: Map<number, number>;
    unverified: Set<number>;
    pictureLeft: Map<number, number | "unknown">;
    pictureRefused: Set<number>;
  },
): EditTarget[] {
  const {
    placed,
    wrecked,
    landedInPlace,
    movedInPlace,
    keptSize,
    planned,
    touchedAs,
    untargeted,
    unconfirmed,
    notRemoved,
    keptOld,
    unverified,
    pictureLeft,
    pictureRefused,
  } = run;
  // 6. Hand back the NEW targets. An update replaces every shape, so the
  //    caller's target is dead as soon as this returns: the pane used to keep
  //    the old one, and its next update resolved a shape id that no longer
  //    existed, was filtered out as "the user deleted this chart", and did
  //    nothing at all — silently. Auto-update died the same way after its
  //    first push. Returning the new target is what lets a caller stay live.
  return alive.map(({ it, at, k, old, wasConfig, another }, i) => {
    // The config THIS entry's chart carries, captured here and nowhere else.
    //
    // The settle plan below used to read `items[i]`, and `i` counts `alive`,
    // not `items` — `alive` is what survives the live-slide and live-shape
    // filters. Drop one item and every later pair is off by one, so the
    // settle wrote chart N's POWERCHART_CONFIG onto chart N+1's shape, then
    // returned true, which cleared `lost` and reported the chart fully
    // re-editable. The user opens a good chart, gets someone else's data, and
    // the next Update writes it in. That is precisely what
    // `settleByCollectionRead`'s own header forbids, reached from the far side.
    //
    // Both triggers are ordinary on the web host: the user deletes one chart
    // and runs Same Scale (the `alive` filter drops it), or the host declines
    // to resolve one shape with the 5010 this repo has logged 66 times in a
    // single run.
    planned[i] = it.opts?.tagData;
    // TOUCHED means written: landed in place, or its old shapes are committed
    // gone — `wrecked` holds a redraw that finished as well as one that failed.
    // A chart a Stop came before, or whose redraw failed before the delete
    // committed, is in neither, and its entry below is the target it went in with.
    if (landedInPlace.has(i) || wrecked.has(i)) touchedAs.set(i, k);
    const stayed = movedInPlace.get(i);
    if (stayed) return stayed;
    // Through `placed`, never by position: a chart that failed above is
    // absent from `rendered`, so `tagged` is shorter than `alive` and
    // indexing it directly would hand every chart after the failure the
    // NEXT chart's shape id — an edit target pointing at somebody else's
    // chart, which the next update would then overwrite.
    const ri = placed.get(i);
    if (ri !== undefined && tagged[ri]?.tagUnconfirmed) unconfirmed.add(i);
    const t = ri === undefined ? undefined : tagged[ri]?.target;
    // No id for the new shape. The caller's old target is the only thing left
    // to hand back, and its `shapeId` names the shape THIS CALL DELETED — so
    // it comes back marked spent. Returning it bare was a trap: the pane kept
    // it as the live edit target and printed "Done." in green, and the next
    // push resolved a dead id, was filtered out as "the user deleted this
    // chart", and told them their chart was gone. There is no correct id here
    // — the new one was never read back — so the signal is the fix, not the
    // value.
    //
    // `wrecked` is what keeps this honest. A chart the stop broke out BEFORE
    // still has its shapes and its target; only one whose delete committed has
    // lost them. An existing test caught a version of this that marked both.
    //
    // The OLD chart's leftovers are said on this answer too: a redraw whose new shape could not be read back still
    // left the old chart's other shapes on the slide, and the pane reads them off whichever target comes back.
    const leftover = leftoversOf({
      it,
      old,
      wasConfig,
      ri,
      tagged,
      keptOld: keptOld.get(i),
      notRemoved: notRemoved.get(i),
      another,
      unverified: unverified.has(i),
      pictureLeft: pictureLeft.get(i),
      pictureRefused: pictureRefused.has(i),
    });
    if (!t) {
      const back = targetWithNoTagResult(it.target, { drew: placed.has(i), wrecked: wrecked.has(i) });
      if (back.lost === "no-config") untargeted.add(i);
      return Object.keys(leftover).length ? { ...back, ...leftover } : back;
    }
    // The origin this pass actually rendered at, paired with where the tagged
    // shape landed — the same (origin, anchor) contract groupAndTagAll wrote to
    // the tag, so the caller's in-memory target and the on-slide tag agree.
    return {
      slideId: it.target.slideId,
      shapeId: t.id,
      left: t.left,
      top: t.top,
      partIds: ri === undefined ? undefined : tagged[ri]?.partIds,
      // The new anchor's own nonce, never the old one's: the old anchor is gone.
      ...(ri !== undefined && tagged[ri]?.nonce ? { nonce: tagged[ri]!.nonce } : {}),
      origin: { ...frameOriginAt(it.target, at), anchorLeft: t.left, anchorTop: t.top },
      // Redrawn and located, but the config tag did not land — so the chart is
      // on the slide and cannot be re-opened. Same signal the insert path
      // carries, for the same reason.
      // A grouping nobody answered: the group may form later round the anchor, and the chart may not be editable (`group-tag.ts`).
      ...(ri !== undefined && tagged[ri]?.tagged
        ? tagged[ri]?.groupUnconfirmed
          ? { lost: "unknown-shape" as const }
          : {}
        : { lost: "no-config" as const }),
      // The size the caller's own copy of the config has to take over, or its
      // next edit is built at the old one. Absent unless the person resized.
      ...(keptSize.has(i) ? { size: keptSize.get(i) } : {}),
      // The parts list the settle could not write after the config: the next Update would delete the anchor alone.
      ...(ri !== undefined && tagged[ri]?.partsUnlisted ? { partsUnlisted: true as const } : {}),
      ...(ri !== undefined && tagged[ri]?.partsUnlistedUnknown ? { partsUnlistedUnknown: true as const } : {}),
      // The old shapes nobody listed stay on the slide; the pane says so. See `parts-list-kept.ts`.
      ...leftover,
    };
  });
}

/** What a chart's binding is looked up by. */
const anchorOf = (t: EditTarget): AnchorRef => ({ slideId: t.slideId, shapeId: t.shapeId, nonce: t.nonce });

/** Bind a legacy chart that was updated in place (its anchor stays); release the binding of an anchor a redraw replaced. */
export function bindingChores(
  alive: { it: { target: EditTarget } }[],
  inPlace: Set<number>,
  redrawn: Map<number, number>,
) {
  return {
    bind: alive.filter((e, i) => inPlace.has(i) && !e.it.target.nonce).map((e) => anchorOf(e.it.target)),
    release: alive.filter((_, i) => redrawn.has(i)).map((e) => anchorOf(e.it.target)),
  };
}

export function recordNamed(ts: EditTarget[]): EditTarget[] {
  for (const t of ts) if (!t.lost) rememberNamedShape(t.slideId, t.shapeId);
  return ts;
}

/** The very end of an update: the settle's targets, then the watch for a first draw the host shows late. */
export async function finishedTargets(
  updated: EditTarget[],
  untagged: ReturnType<typeof chartsToSettle>,
  k: { untargeted: Set<number>; unconfirmed: Set<number> },
  lateWatch: Map<number, { slideId: string; ids: string[] }>,
): Promise<EditTarget[]> {
  const final = untagged.length ? await settledTargets(updated, untagged, k) : updated;
  await watchForLateCopies(final, lateWatch);
  return final;
}

/** The tail of an update: settle the config tags the drawing context lost, and answer each chart's target as the settle left it. */
async function settledTargets(
  updated: EditTarget[],
  untagged: ReturnType<typeof chartsToSettle>,
  k: { untargeted: Set<number>; unconfirmed: Set<number> },
): Promise<EditTarget[]> {
  const blind = new Set<string>();
  const nonces = new Map<string, string>();
  const unanswered = new Set<string>();
  const settledIds = await settleUntaggedCharts(untagged, blind, nonces, unanswered);
  // Per chart, by INDEX: a run where one settle landed and another did not must
  // not report both as re-editable, and the pane reads `lost` per target. Shape
  // id cannot do this job — the charts that most need the settle are exactly
  // the ones with no id to be keyed by.
  const settled = updated.map((t, i) =>
    afterSettle(t, settleFacts(i, { settledIds, ...k, blind, nonces, unanswered })),
  );
  // The settle wrote the config (and a nonce) alone; an ungrouped chart's list of parts rode the refused tag sync.
  return keepSettledPartsListed(updated, settled);
}

/** What the run knows about chart `i` that `afterSettle` needs: the settle's answer and how its config write ended. */
function settleFacts(
  i: number,
  k: {
    settledIds: Set<string>;
    untargeted: Set<number>;
    blind: Set<string>;
    /** Charts the settle sent a config write for that the host never answered: it may have landed. */
    unanswered: Set<string>;
    unconfirmed: Set<number>;
    nonces: Map<string, string>;
  },
): Parameters<typeof afterSettle>[1] {
  return {
    settled: k.settledIds.has(String(i)),
    untargeted: k.untargeted.has(i),
    blind: k.blind.has(String(i)),
    nonce: k.nonces.get(String(i)),
    // Refused unless its add was accepted and only the readback failed (`GroupingRun.unconfirmed`).
    refused: !k.unconfirmed.has(i) && !k.unanswered.has(String(i)),
  };
}

/**
 * What a target is worth once the settle has had its turn.
 *
 * A settle that lands puts the config back on the slide, so the chart IS
 * re-editable again and `no-config` should go. That is what this did — and it
 * stripped the marker without asking whether the target it was clearing still
 * NAMED anything.
 *
 * For a chart whose new shapes were never read back, `shapeId` names the shape
 * THIS call deleted; `untargeted` is the set of exactly those. Handing one back
 * bare is the trap the update path already documents twenty lines up: the pane
 * keeps it as the live edit target and prints "Done." in green, and the next
 * push resolves a dead id, is filtered out as "the user deleted this chart",
 * and tells them their chart is gone. The settle succeeding made that WORSE,
 * because it is the one path that cleared the marker protecting against it.
 *
 * `unknown-shape` is the honest answer and the pane already says the right
 * thing for it — "PowerPoint would not say where the new chart landed … click
 * the chart and press Edit it to carry on" — which is now true rather than
 * pessimistic: the config did land, so clicking the chart works.
 *
 * A settle that did NOT land has two kinds of answer. Its look at the slide was whole and the chart was not on it, so the config is
 * not there and `no-config` stands. Or its look was blind (empty, short, hollow: `blind`), and then nothing says the config is
 * missing: the drawing context's tag write is reported failed when its readback was refused, and the tag had landed anyway (the deck
 * scan found the new config, while the pane said "no longer editable ... Undo"). That one is `unknown-shape`, the same honest
 * "click the chart and press Edit it", and it never writes onto a shape found this way.
 *
 * But only where the write was not REFUSED (`refused`; false for a chart whose config add the drawing context accepted and only
 * its readback failed, `GroupingRun.unconfirmed`). A write the host rejected (the add threw, or the sync carrying it was rejected)
 * left no config anywhere, so a blind look proves nothing either way and `no-config` stands: Edit would find nothing.
 */
export function afterSettle(
  t: EditTarget,
  o: { settled: boolean; untargeted: boolean; blind?: boolean; refused?: boolean; nonce?: string },
): EditTarget {
  if (t.lost !== "no-config") return t;
  if (!o.settled) return o.blind && !o.refused ? { ...t, lost: "unknown-shape" } : t;
  if (o.untargeted) return { ...t, lost: "unknown-shape" };
  const { lost: _lost, ...ok } = t;
  // The settle wrote a nonce with the config, on the anchor the target names: it carries it, so a later id reuse is told apart.
  return o.nonce ? { ...ok, nonce: o.nonce } : ok;
}
