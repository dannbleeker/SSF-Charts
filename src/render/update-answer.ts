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
 * What an update hands back for a chart whose group-and-tag step produced no target at all. Two situations look
 * identical from here:
 *
 * - Drew, then lost its identity: `groupAndTagAll` could not group it, tag it or read an id back (measured: a real
 *   PowerPoint did all three, ending `InvalidParam passed to GetItem(id)`). The chart is on the slide with no
 *   config, so it is `no-config`: there, but not re-openable. The settle pass keys on that marker.
 * - Never drew: a stop or a failed draw came before the old chart was deleted (the new chart is drawn first), so the
 *   chart still has its shapes and its old target is still true: it comes back untouched.
 */
export function targetWithNoTagResult(old: EditTarget, drew: boolean): EditTarget {
  return drew ? { ...old, lost: "no-config" } : old;
}

/**
 * `targets` with the per-chart answer attached (see `UpdatedTargets`). `touchedAs` maps an index in `targets` to the
 * index of the chart asked about that it answers for, and holds only the charts this call touched; the rest stay
 * `null`. It comes from the call's own bookkeeping because a target cannot say it: the one a Stop left alone and the
 * one an in-place edit returned are the same object.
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

/** The charts an update drew whose config tag did not land, as the settle pass wants them, keyed by index in `updated`. */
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
      // `planned`, not `items`: the two index spaces differ once an item is filtered out.
      .map((t, i) => ({ t, i, tagData: planned[i] }))
      .filter(({ t, tagData }) => t.lost === "no-config" && tagData)
      .map(({ t, i, tagData }) => ({
        key: String(i),
        slideId: t.slideId,
        tagData: tagData!,
        // Omitted for a chart whose new shapes were never read back: its `shapeId` names the shape this call deleted.
        shapeId: untargeted.has(i) ? undefined : t.shapeId,
        // With no id the name search has only where the chart was drawn to tell it from a table beside it.
        box: untargeted.has(i) ? drawn.get(i) : undefined,
      }))
  );
}

/** What the old chart (and the new one's loose shapes) left on the slide after a redraw, as fields of the answer (see `parts-list-kept.ts`). */
function leftoversOf(c: {
  it: UpdateItem;
  old: ResolvedChart["old"];
  wasConfig: ResolvedChart["wasConfig"];
  wasScene: ResolvedChart["wasScene"];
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
  const { it, old, wasConfig, wasScene, ri, tagged, keptOld, notRemoved } = c;
  // An ungrouped chart redrawn with no parts list: only its anchor could be deleted. A delete that was not verified (the
  // listing behind it was short) may not have happened, so no number counted on the assumption that it did: said as "may still be there".
  const estimated =
    ri === undefined || c.unverified
      ? undefined
      : unlistedOldShapes({ target: it.target, old, config: wasConfig, drawn: wasScene });
  // The old group's loose shapes (a subset group) are on no list: the target it was handed carries their count. A never-grouped
  // chart carries a count too, but those shapes are on its list, so `unlistedLoose` gives 0 for it.
  const loose = ri === undefined ? 0 : unlistedLoose(it.target);
  const leftKept = (ri === undefined || c.unverified ? 0 : (keptOld ?? 0)) + loose;
  // The estimate stands in for a list the chart lacks. When the slide's listing counted old shapes the redraw left (`leftKept`),
  // those are the shapes the estimate guesses at; saying both made the pane report twice what is there.
  const leftBehind = leftKept ? undefined : estimated;
  // The list it carried was another chart's (a Ctrl+D copy's): its own other shapes were never listed, so none was taken or
  // can be counted. Said as "some may still be on the slide", with no number.
  const listIsNotItsOwn = ri !== undefined && (c.unverified || listIsAnothers(it.target.partIds, c.another));
  const newTag = ri === undefined ? undefined : tagged[ri];
  const newLoose = newTag?.loose;
  return {
    ...(typeof leftBehind === "number" ? { leftBehind } : {}),
    ...(leftKept ? { leftKept } : {}),
    ...(leftBehind === LEFT_BEHIND_UNKNOWN || listIsNotItsOwn ? { leftBehindUnknown: true as const } : {}),
    ...(ri !== undefined && c.unverified ? { oldUnconfirmed: true as const } : {}),
    // The new chart's own shapes the group did not take.
    ...(newLoose ? { looseShapes: newLoose } : {}),
    ...(newLoose && newTag?.looseUngrouped ? { looseUngrouped: true as const } : {}),
    ...(newTag?.missing ? { missingShapes: newTag.missing } : {}),
    // The old chart is still on the slide under this one: the delete was ignored.
    ...(notRemoved ? { oldNotRemoved: notRemoved } : {}),
    ...(c.pictureLeft === "unknown" ? { pictureLeftUnknown: true as const } : {}),
    ...(typeof c.pictureLeft === "number" && c.pictureLeft > 0 ? { pictureLeft: c.pictureLeft } : {}),
    ...(c.pictureRefused ? { pictureRefused: 1 } : {}),
  };
}

/** The new target of every chart that survived the resolve, in `alive` order, with the bookkeeping the settle and the per-item answer need. */
export function updatedTargetsFor(
  alive: ResolvedChart[],
  tagged: Awaited<ReturnType<typeof groupAndTagAll>>,
  run: {
    placed: Map<number, number>;
    wrecked: Set<number>;
    landedInPlace: Set<number>;
    movedInPlace: Map<number, EditTarget>;
    keptSize: Map<number, { width: number; height: number }>;
    /** Each returned target's own `tagData`, in the same index space as the result. */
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
  // An update replaces every shape, so the caller's target is dead once this returns; handing back the new one is what lets
  // the caller's next update resolve a live id instead of being filtered out as "the user deleted this chart".
  return alive.map(({ it, at, k, old, wasConfig, wasScene, another }, i) => {
    // The config this entry's chart carries, captured here: `i` counts `alive`, not `items`, so reading `items[i]` shifted
    // every later pair by one after a filtered item and wrote chart N's config onto chart N+1's shape. Both triggers are
    // ordinary on the web host (the user deleted a chart before Same Scale; the host declined one shape with 5010).
    planned[i] = it.opts?.tagData;
    // Touched means written: landed in place, or the delete of its old shapes was asked for (`wrecked`). A chart a Stop came before, or
    // whose redraw failed, is in neither, and its entry below is the target it went in with.
    if (landedInPlace.has(i) || wrecked.has(i)) touchedAs.set(i, k);
    const stayed = movedInPlace.get(i);
    if (stayed) return stayed;
    // Through `placed`, never by position: a chart that failed above is absent from `rendered`, so `tagged` is shorter than
    // `alive` and indexing it directly would hand later charts the next chart's shape id.
    const ri = placed.get(i);
    if (ri !== undefined && tagged[ri]?.tagUnconfirmed) unconfirmed.add(i);
    const t = ri === undefined ? undefined : tagged[ri]?.target;
    // No id for the new shape: the caller's old target is all that is left to hand back, and its `shapeId` names the shape
    // this call deleted, so it comes back marked spent (bare, the pane would keep it as the live target and print "Done.").
    // A chart that never drew keeps its shapes and its target and goes back untouched. The old chart's leftovers are said on
    // this answer too, since the pane reads them off whichever target comes back.
    const leftover = leftoversOf({
      it,
      old,
      wasConfig,
      wasScene,
      ri,
      tagged,
      keptOld: keptOld.get(i),
      notRemoved: notRemoved.get(i),
      another,
      unverified: unverified.has(i),
      pictureLeft: pictureLeft.get(i),
      // Only for a chart whose new drawing stands: one that failed its proof was dropped from `placed` and keeps its old chart.
      pictureRefused: ri !== undefined && pictureRefused.has(i),
    });
    if (!t) {
      const back = targetWithNoTagResult(it.target, placed.has(i));
      if (back.lost === "no-config") untargeted.add(i);
      return Object.keys(leftover).length ? { ...back, ...leftover } : back;
    }
    // The origin this pass rendered at, paired with where the tagged shape landed: the same contract `groupAndTagAll` wrote to the tag.
    return {
      slideId: it.target.slideId,
      shapeId: t.id,
      left: t.left,
      top: t.top,
      partIds: ri === undefined ? undefined : tagged[ri]?.partIds,
      // A picture is one shape, no group (`EditTarget.anchorIsNoGroup`). One the host refused was drawn as shapes.
      ...(it.opts?.pictureBase64 && !pictureRefused.has(i) ? { anchorIsNoGroup: true as const } : {}),
      // The new anchor's own nonce, never the old one's: the old anchor is gone.
      ...(ri !== undefined && tagged[ri]?.nonce ? { nonce: tagged[ri]!.nonce } : {}),
      origin: { ...frameOriginAt(it.target, at), anchorLeft: t.left, anchorTop: t.top },
      // No config tag: on the slide but not re-openable. A grouping nobody answered: the group may form later round the anchor (`group-tag.ts`).
      ...(ri !== undefined && tagged[ri]?.tagged
        ? tagged[ri]?.groupUnconfirmed
          ? { lost: "unknown-shape" as const }
          : {}
        : { lost: "no-config" as const }),
      // The size the caller's own config has to take over, or its next edit is built at the old one.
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
  // Per chart, by index: shape id cannot key this, since the charts that most need the settle have no id.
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
 * A settle that lands puts the config back, so `no-config` goes. But for a chart whose new shapes were never read back
 * (`untargeted`) `shapeId` names the shape this call deleted: it becomes `unknown-shape` ("click the chart and press Edit
 * it"; the config did land, so that works), never a bare live target.
 *
 * A settle that did not land has two kinds of answer. Its look at the slide was whole and the chart was not on it: the
 * config is not there and `no-config` stands. Or its look was blind (empty, short, hollow: `blind`): nothing says the config
 * is missing, because the drawing context's tag write is reported failed when its readback was refused, and the tag has
 * landed anyway (measured). That is `unknown-shape`, and the settle never writes onto a shape found this way.
 *
 * Only where the write was not refused (`refused`; false for a config add the drawing context accepted and only its
 * readback failed, `GroupingRun.unconfirmed`). A write the host rejected (the add threw, or its sync was rejected) left no
 * config anywhere, so a blind look proves nothing and `no-config` stands.
 */
export function afterSettle(
  t: EditTarget,
  o: { settled: boolean; untargeted: boolean; blind?: boolean; refused?: boolean; nonce?: string },
): EditTarget {
  if (t.lost !== "no-config") return t;
  if (!o.settled) return o.blind && !o.refused ? { ...t, lost: "unknown-shape" } : t;
  if (o.untargeted) return { ...t, lost: "unknown-shape" };
  const { lost: _lost, ...ok } = t;
  // The settle wrote a nonce with the config on the anchor the target names; carrying it tells a later id reuse apart.
  return o.nonce ? { ...ok, nonce: o.nonce } : ok;
}
