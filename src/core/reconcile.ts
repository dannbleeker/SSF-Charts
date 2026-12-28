/**
 * Reconciliation: deciding what a demo run ACTUALLY produced, after the host has stopped moving.
 *
 * The inline checks in `insertDemoDeck` fire while the host is still catching up (an abandoned sync can commit a batch
 * minutes after the timeout that gave up on it), so a readback taken then is a snapshot of a host mid-flight. Acting on it
 * duplicated charts on a retry, stamped NOT COMPLETE onto complete charts, reported complete slides blank and gave five
 * charts one config tag. No timeout fixes that; once the run has finished and the host has settled, the deck itself says
 * what happened. Every demo slide carries a `POWERCHART_DEMO_SLOT` tag naming its item, so one settled pass over the added
 * range can pair slides with intent and repair the difference.
 *
 * This module is that decision, kept pure: snapshots in, a plan of actions out; no Office.js, no I/O, no clock, so every
 * rule is unit-testable (the host it exists to survive cannot be run in CI).
 */

/**
 * The banner shape `stampSlide` writes on a slide it believes came out short. Not renamed with the product: the banner is
 * written into the deck and found again by this exact name, so a rename would strand every banner already out there. See
 * `CHART_TAG` in `render/chart-tags.ts`.
 */
export const NOT_COMPLETE_NAME = "PowerChart:not-complete";

/**
 * Minimum content-vs-expected ratio for a slide to count as a real, if incomplete, chart rather than wreckage; this module's
 * own number. At 85%, losing a few shapes of a ~40-shape chart still leaves a chart worth keeping and grouping.
 */
const PARTIAL_CONTENT_THRESHOLD = 0.85;

/** One slide in the run's added range, as read back AFTER the run. */
export interface SlideSnapshot {
  /** 0-based deck index at snapshot time. */
  index: number;
  /** Item index from `POWERCHART_DEMO_SLOT`, or null when the tag is absent. */
  slot: number | null;
  /** Item title from the slot tag, for reporting. Null when untagged. */
  title: string | null;
  /**
   * Which RUN wrote this slide: the token from the slot tag. Null when the tag carries none.
   *
   * Slot indices restart at 0 every run and the demo deck's titles are fixed, so slot+title identifies an item but not an
   * occurrence of it: without the token, a second run's slides look like twins of the first's and a repair pass deletes one.
   * PowerPoint's Duplicate Slide copies the tag too.
   */
  run?: string | null;
  /**
   * The slide's own id when the readback could read it. A repair step that writes by INDEX proves the slide at that index
   * still has this id first (`slide-proof.ts`); absent, it proves the slot tag, the run and the shape count only.
   */
  slideId?: string;
  /** Top-level shapes on the slide, INCLUDING any banner. */
  shapes: number;
  /**
   * Children of the SSF Charts group, when the item landed grouped. A grouped chart is ONE top-level shape, so `shapes` alone
   * would read a complete chart as 1. Absent when nothing is grouped. Not proof of completeness (`rescueGroupAndTag` groups
   * whatever landed), which is why it is a count and not a flag.
   */
  groupChildren?: number;
  /**
   * A SSF Charts group is present on the slide. Set even when its child count could not be read (a host without PowerPointApi
   * 1.8 has no way in): grouping only runs AFTER a render finished, so the group is evidence the item landed, and a slide we
   * cannot measure is one we must not "repair".
   */
  grouped?: boolean;
  /** A `PowerChart:not-complete` banner is present. */
  stamped: boolean;
  /** A `POWERCHART_CONFIG` tag is present, i.e. the chart is re-editable. */
  tagged: boolean;
  /**
   * `tagged` was actually established. False means the readback could not see this slide's shapes and learned nothing about
   * its tags, which is NOT the same as learning it has none: read as "no tags" it would rewrite charts whose config is
   * correct. Absent means determined.
   */
  tagRead?: boolean;
}

/** What the run set out to draw, one entry per demo item. */
export interface ExpectedItem {
  /** Item index — matches `SlideSnapshot.slot`. */
  slot: number;
  title: string;
  /** `estimateOfficeShapes(scene)` — what a complete render puts on the slide. */
  shapes: number;
  /** The item is a chart with config to re-edit, so it should end up tagged. */
  chart: boolean;
  /** Deliberately not rendered (over the shape budget) — its banner is honest. */
  skipped?: boolean;
  /**
   * What the RUN believes it left on the slide: `false` means the config tag's write was attempted and did not commit. This
   * outranks the readback, being knowledge rather than observation: where the readback cannot see a tag, a run that knows its
   * write failed repairs, and one that believes it succeeded leaves the slide alone.
   */
  wroteTag?: boolean;
}

/**
 * One repair, naming its slide by deck index at PLAN time. Deletes are ordered descending (`orderActions`), since deleting
 * slide 5 renumbers everything after it.
 */
export type ReconcileAction =
  /** Remove a banner that contradicts the shapes underneath it. */
  | { kind: "unstamp"; index: number; slot: number | null; reason: string }
  /** Group + tag a chart the run left loose, making it re-editable again. */
  | { kind: "regroup"; index: number; slot: number; reason: string }
  /** Write the config tag onto a chart that is already ONE object but carries none; there is nothing to group. */
  | { kind: "retag"; index: number; slot: number; reason: string }
  /** Delete a slide — only ever a provably redundant twin or an empty stray. */
  | { kind: "delete"; index: number; slot: number | null; reason: string };

/** What became of one expected item, once the deck was actually read. */
export interface SlotVerdict {
  slot: number;
  title: string;
  /**
   * - `rendered` — a slide carries at least the expected shape count.
   * - `partial` — a slide carries most of it (see PARTIAL_CONTENT_THRESHOLD).
   * - `wreckage` — a slide exists but holds less than that.
   * - `empty` — a slide exists with no content shapes at all.
   * - `lost` — no slide in the added range claims this item.
   * - `skipped` — intentionally not drawn; the banner stands.
   */
  status: "rendered" | "partial" | "wreckage" | "empty" | "lost" | "skipped";
  /** Content shapes on the kept slide (banner excluded). 0 when lost. */
  shapes: number;
  /** Expected shape count, so a report can say "31 of 36". */
  expected: number;
  /**
   * Whether `shapes` was COUNTED, or copied from `expected` because the host would not count it. A grouped slide's children are
   * unreachable on this host, so this is the normal case: the slide is reported complete, since the group proves the render
   * reached the end, with the expected count in `shapes`. That is defensible only if it is not printed as if it were a
   * measurement. Grounded in what this host does in the round archive (no group-children read has ever answered), not in an
   * upstream ticket.
   */
  measured: boolean;
  /** Deck index of the slide kept for this item, or null when lost. */
  index: number | null;
  /** Re-editable: a config tag is present, or a regroup action will add one. */
  tagged: boolean;
  /** Slides that claimed this slot beyond the one kept. */
  duplicates: number;
}

/** A slide inside the added range that no expected item claims. */
export interface OrphanSlide {
  index: number;
  shapes: number;
  stamped: boolean;
  /** True when it holds no content and is safe to drop. */
  blank: boolean;
}

/** The whole verdict: what to do, and what the run really produced. */
export interface ReconcilePlan {
  /** Apply deletes in descending `index` — see `ReconcileAction`. */
  actions: ReconcileAction[];
  verdicts: SlotVerdict[];
  orphans: OrphanSlide[];
  summary: {
    items: number;
    rendered: number;
    partial: number;
    lost: number;
    skipped: number;
    /** Items whose slide holds content but too little to call a chart. */
    wreckage: number;
    /** Items whose kept slide has no content shapes at all. */
    empty: number;
    /** Slides queued for deletion as redundant twins. */
    duplicates: number;
    /** Banners queued for removal because the chart underneath is real. */
    falseStamps: number;
    /** Charts queued for group + tag, i.e. currently not re-editable. */
    untagged: number;
    /** Slides in range claimed by no item. */
    orphans: number;
    /** Charts the readback could not measure, so their re-editability is unknown and no repair was attempted. */
    undetermined: number;
    /**
     * Of the `rendered` count, how many were ASSUMED complete rather than counted (see `SlotVerdict.measured`). Separate from
     * `undetermined`, which is about a chart's TAG; a run where this equals `rendered` has verified nothing about completeness.
     */
    assumed: number;
  };
}

export interface ReconcileOptions {
  /**
   * Delete untagged, contentless slides inside the added range. Off by default: deleting something we cannot positively
   * identify is the one mistake a repair pass must never make. The pane turns it on for its own run's range.
   */
  dropOrphanBlanks?: boolean;
  /**
   * This run's token. When set, a slide is paired to an item only if its slot tag carries the SAME token (`SlideSnapshot.run`);
   * other slides fall through to `orphans`: reported, never claimed, never deleted as somebody's twin. Unset matches on slot
   * and title alone, which is only safe when the snapshots are already bounded to one run's own added range.
   */
  run?: string;
}

/** Why a slide was not paired to one of this run's items. */
export type ClaimRefusal = "no-slot-tag" | "unknown-slot" | "another-run" | "another-title";

/** Which of this run's items a slide belongs to, or why it belongs to none. ONE rule, shared by `planReconcile` and `refusedClaims`. */
function claimFor(
  s: SlideSnapshot,
  known: Map<number, ExpectedItem>,
  opts: ReconcileOptions,
): { item: ExpectedItem } | { refused: ClaimRefusal } {
  if (s.slot === null) return { refused: "no-slot-tag" };
  // A slot tag naming an item the run never had is a stale slide from an EARLIER run in the same range: unclaimed, so it can
  // never be deleted as somebody's twin.
  const item = known.get(s.slot);
  if (!item) return { refused: "unknown-slot" };
  // The run token: slot+title names an ITEM, not an occurrence of it, so across two runs every slide has a twin. A slide whose
  // token does not match is not ours to touch.
  if (opts.run !== undefined && (s.run ?? null) !== opts.run) return { refused: "another-run" };
  // The slot INDEX is not unique across runs: each results page is inserted by its own `insertDemoDeck` call and lands with
  // slot 0, the title slide's slot. The title on the tag disambiguates them.
  if (s.title !== null && s.title !== item.title) return { refused: "another-title" };
  return { item };
}

/**
 * The slides that carry a slot tag and were still not claimed, and why. It explains a pass that read slot-tagged slides back
 * and queued NO duplicates: either the claims were refused here, or they were claimed and every twin was kept as evidence
 * (see `keptTwins`). Both callers pass a range their own run has just added, so a slide here is an anomaly, and a healthy
 * pass returns nothing.
 */
export function refusedClaims(
  snapshots: SlideSnapshot[],
  expected: ExpectedItem[],
  opts: ReconcileOptions = {},
): { index: number; slot: number; reason: ClaimRefusal; run: string | null; title: string | null }[] {
  const known = new Map(expected.map((e) => [e.slot, e]));
  const out: { index: number; slot: number; reason: ClaimRefusal; run: string | null; title: string | null }[] = [];
  for (const s of snapshots) {
    if (s.slot === null) continue;
    const verdict = claimFor(s, known, opts);
    if ("refused" in verdict)
      out.push({ index: s.index, slot: s.slot, reason: verdict.refused, run: s.run ?? null, title: s.title });
  }
  return out;
}

/**
 * What `contentShapes` returns for a grouped slide whose children could not be counted: the one case where the honest answer
 * is "we cannot tell", and every rule below leaves such a slide alone rather than guess.
 */
const UNKNOWN_CONTENT = -1;

/** Shapes that are the item's: the group's children when it landed grouped, otherwise the top-level count less the banner. */
function contentShapes(s: SlideSnapshot): number {
  if (s.groupChildren !== undefined) return s.groupChildren;
  if (s.grouped) return UNKNOWN_CONTENT;
  return Math.max(0, s.shapes - (s.stamped ? 1 : 0));
}

/**
 * How re-editable a slide already is: a config tag (2), then a group with none
 * (1) — one `retag` away — then a loose pile (0), which needs a regroup AND a
 * tag, two writes that can each fail.
 */
function editable(s: SlideSnapshot): number {
  return s.tagged ? 2 : s.grouped ? 1 : 0;
}

/**
 * Pick the slide to keep when several claim one item: most content wins, then
 * an unstamped slide over a stamped one, then the more re-editable one (see
 * `editable`), then the earliest — so a deck's reading order is preserved when
 * two attempts landed the same chart.
 */
function pickKeeper(group: SlideSnapshot[]): SlideSnapshot {
  // A grouped slide we cannot measure still outranks a loose pile of shapes: it is the re-editable one, and only exists
  // because a render finished.
  const rank = (s: SlideSnapshot): number => {
    const c = contentShapes(s);
    return c === UNKNOWN_CONTENT ? Number.MAX_SAFE_INTEGER : c;
  };
  return group.reduce((best, s) => {
    const bc = rank(best);
    const sc = rank(s);
    if (sc !== bc) return sc > bc ? s : best;
    if (s.stamped !== best.stamped) return best.stamped ? s : best;
    // Equal content: keep the copy that is already re-editable. Otherwise a counted group ties with a loose pile of the same
    // size and the earliest index wins, which can keep the loose copy and delete the grouped, tagged one (the natural retry
    // shape: attempt 1 timed out before grouping, attempt 2 grouped and tagged).
    if (editable(s) !== editable(best)) return editable(s) > editable(best) ? s : best;
    return s.index < best.index ? s : best;
  });
}

/**
 * Why a twin of the keeper was kept rather than deleted. Only the first two are reached today: `pickKeeper` ranks an uncounted
 * group and the fullest copy first. The last two keep `twinVerdict` the plan's rule word for word.
 */
export type TwinKept = "keeper-unmeasured" | "keeper-incomplete" | "twin-unmeasured" | "twin-larger";

/** Whether a twin may be deleted, or why it is kept as evidence (`null` means delete it). One rule, shared by `planReconcile` and `keptTwins`. */
function twinVerdict(keeper: SlideSnapshot, other: SlideSnapshot, item: ExpectedItem): TwinKept | null {
  const kept = contentShapes(keeper);
  if (kept === UNKNOWN_CONTENT) return "keeper-unmeasured";
  if (kept < item.shapes) return "keeper-incomplete";
  const theirs = contentShapes(other);
  if (theirs === UNKNOWN_CONTENT) return "twin-unmeasured";
  if (theirs > kept) return "twin-larger";
  return null;
}

/** Every slide paired to the item it claims, in deck order, and the ones that claim none. One pairing, shared by `planReconcile` and `keptTwins`. */
function pairSlides(
  snapshots: SlideSnapshot[],
  expected: ExpectedItem[],
  opts: ReconcileOptions,
): { bySlot: Map<number, SlideSnapshot[]>; unclaimed: SlideSnapshot[] } {
  const known = new Map(expected.map((e) => [e.slot, e]));
  const bySlot = new Map<number, SlideSnapshot[]>();
  const unclaimed: SlideSnapshot[] = [];
  for (const s of snapshots) {
    const verdict = claimFor(s, known, opts);
    if ("refused" in verdict) {
      unclaimed.push(s);
      continue;
    }
    const group = bySlot.get(verdict.item.slot);
    if (group) group.push(s);
    else bySlot.set(verdict.item.slot, [s]);
  }
  return { bySlot, unclaimed };
}

/**
 * The twins the plan kept as evidence instead of deleting, and why: the other half of `refusedClaims`. A keeper whose group
 * children could not be counted is `UNKNOWN_CONTENT`, and no twin can be proven redundant against it.
 */
export function keptTwins(
  snapshots: SlideSnapshot[],
  expected: ExpectedItem[],
  opts: ReconcileOptions = {},
): {
  slot: number;
  expected: number;
  keeper: { index: number; shapes: number; grouped: boolean; groupChildren: number | null };
  twin: { index: number; shapes: number; grouped: boolean; groupChildren: number | null };
  reason: TwinKept;
}[] {
  const { bySlot } = pairSlides(snapshots, expected, opts);
  const facts = (s: SlideSnapshot) => ({
    index: s.index,
    shapes: s.shapes,
    grouped: s.grouped === true,
    groupChildren: s.groupChildren ?? null,
  });
  const out: ReturnType<typeof keptTwins> = [];
  for (const item of expected) {
    const group = bySlot.get(item.slot) ?? [];
    if (group.length < 2) continue;
    const keeper = pickKeeper(group);
    for (const other of group) {
      if (other === keeper) continue;
      const reason = twinVerdict(keeper, other, item);
      if (reason)
        out.push({ slot: item.slot, expected: item.shapes, keeper: facts(keeper), twin: facts(other), reason });
    }
  }
  return out;
}

/** The verdict on one expected item, and whether its tag state was left undetermined. */
interface ItemJudgement {
  verdict: SlotVerdict;
  /** A chart whose readback could not establish its tag either way. */
  undetermined: boolean;
}

/** An item no slide claims: `lost`, with nothing to repair. */
function lostVerdict(item: ExpectedItem): SlotVerdict {
  return {
    slot: item.slot,
    title: item.title,
    status: "lost",
    shapes: 0,
    // A lost item was measured in the only sense that matters: the deck was read and no slide claimed the slot.
    measured: true,
    expected: item.shapes,
    index: null,
    tagged: false,
    duplicates: 0,
  };
}

/** What became of one item, given the slides that claim it; every repair its slides need is pushed onto `actions`. */
function judgeItem(item: ExpectedItem, group: SlideSnapshot[], actions: ReconcileAction[]): ItemJudgement {
  if (group.length === 0) return { verdict: lostVerdict(item), undetermined: false };

  const keeper = pickKeeper(group);
  const kept = contentShapes(keeper);
  // A grouped slide whose children we could not count needs no repair (grouping is the repair) and authorises none: with no
  // number to compare against, no twin can be PROVEN redundant.
  const unmeasured = kept === UNKNOWN_CONTENT;
  const complete = unmeasured || kept >= item.shapes;
  let duplicates = 0;
  for (const other of group) {
    if (other === keeper) continue;
    duplicates++;
    if (twinVerdict(keeper, other, item) === null) {
      actions.push({
        kind: "delete",
        index: other.index,
        slot: item.slot,
        reason: `duplicate of slide ${keeper.index + 1} (${item.title})`,
      });
    }
    // else: kept as evidence — reported through `duplicates`, never deleted,
    // and named with its reason by `keptTwins`.
  }

  let tagged = keeper.tagged;
  // What a report prints for an unmeasurable slide: the intent, since the group proves the render reached the end.
  const shown = unmeasured ? item.shapes : kept;
  const verdictWith = (status: SlotVerdict["status"]): SlotVerdict => ({
    slot: item.slot,
    title: item.title,
    status,
    shapes: shown,
    expected: item.shapes,
    measured: !unmeasured,
    index: keeper.index,
    tagged,
    duplicates,
  });
  if (item.skipped) return { verdict: verdictWith("skipped"), undetermined: false };

  if (keeper.stamped && complete) {
    actions.push({
      kind: "unstamp",
      index: keeper.index,
      slot: item.slot,
      // `shown`, not `kept`: an unmeasured slide's `kept` is the -1 sentinel, and a human reads this.
      reason: `${shown} of ${item.shapes} shapes present — the banner is stale`,
    });
  }

  const worthGrouping = unmeasured || (item.shapes > 0 && kept >= Math.ceil(item.shapes * PARTIAL_CONTENT_THRESHOLD));
  // Grouped and tagged are different facts: a degraded picture is ONE shape named `PowerChart`, so `grouped` is true while
  // `tagged` is false and only the tag is missing. Loose shapes need grouping AND tagging.
  // Never repair on evidence we do not have: `tagRead === false` means the readback learned nothing about this slide's tags,
  // and acting on that rewrites correct charts. The run's own knowledge goes first, though: a write it watched fail needs no
  // second opinion (`ExpectedItem.wroteTag`).
  const tagKnown = keeper.tagRead !== false || item.wroteTag === false;
  if (item.chart && worthGrouping && !keeper.tagged && tagKnown) {
    actions.push(
      keeper.grouped
        ? {
            kind: "retag",
            index: keeper.index,
            slot: item.slot,
            reason: "chart is one object but carries no config tag",
          }
        : {
            kind: "regroup",
            index: keeper.index,
            slot: item.slot,
            reason: `chart is loose and untagged (${kept} shapes)`,
          },
    );
    tagged = true;
  }

  const undetermined = item.chart && !keeper.tagged && !tagKnown;
  const status: SlotVerdict["status"] =
    kept === 0 ? "empty" : complete ? "rendered" : worthGrouping ? "partial" : "wreckage";
  return { verdict: verdictWith(status), undetermined };
}

/** The slides in range that claim no item, reported as orphans; for an empty one that is provably ours, a delete is pushed onto `actions`. */
function reportOrphans(unclaimed: SlideSnapshot[], opts: ReconcileOptions, actions: ReconcileAction[]): OrphanSlide[] {
  const orphans: OrphanSlide[] = [];
  for (const s of unclaimed) {
    const content = contentShapes(s);
    const blank = content === 0;
    // Never report the "could not measure" sentinel as a shape count.
    orphans.push({ index: s.index, shapes: Math.max(0, content), stamped: s.stamped, blank });
    // A blank slide that carries somebody else's identity is an earlier run's, or a user's copy, and must never be swept as our
    // own litter. Identity is the slot tag OR the run token: they travel together in a well-formed tag, so when only one
    // survived (a half-written tag) that half is the only thing saying whose slide this is.
    const foreignRun = opts.run !== undefined && s.run != null && s.run !== opts.run;
    const somebodyElses = s.slot !== null || foreignRun;
    if (blank && !somebodyElses && opts.dropOrphanBlanks) {
      actions.push({
        kind: "delete",
        index: s.index,
        slot: null,
        reason: "empty slide left behind by a lost add",
      });
    }
  }
  return orphans;
}

/**
 * Deletes last and in descending index, so each one's index is still valid when
 * it runs — the applier relies on this ordering and a test pins it. Every other
 * action keeps its deck order.
 */
function orderActions(actions: ReconcileAction[]): void {
  actions.sort((a, b) => {
    if (a.kind === "delete" && b.kind === "delete") return b.index - a.index;
    if (a.kind === "delete") return 1;
    if (b.kind === "delete") return -1;
    return a.index - b.index;
  });
}

/** The plan's headline counts, read off the verdicts and actions it holds. */
function summarize(
  expected: ExpectedItem[],
  verdicts: SlotVerdict[],
  actions: ReconcileAction[],
  orphans: OrphanSlide[],
  undetermined: number,
): ReconcilePlan["summary"] {
  const count = (s: SlotVerdict["status"]): number => verdicts.filter((v) => v.status === s).length;
  return {
    items: expected.length,
    rendered: count("rendered"),
    partial: count("partial"),
    lost: count("lost"),
    skipped: count("skipped"),
    wreckage: count("wreckage"),
    empty: count("empty"),
    duplicates: actions.filter((a) => a.kind === "delete" && a.slot !== null).length,
    falseStamps: actions.filter((a) => a.kind === "unstamp").length,
    untagged: actions.filter((a) => a.kind === "regroup" || a.kind === "retag").length,
    orphans: orphans.length,
    undetermined,
    // Counted off the verdicts, so it cannot drift from the `measured` flag.
    assumed: verdicts.filter((v) => v.status === "rendered" && !v.measured).length,
  };
}

/**
 * Decide what to repair. Pure: same inputs, same plan, no host involved.
 *
 * The rules, in the order they are applied per item:
 *
 * 1. No slide claims the item → `lost`. Nothing to repair; the run has to say
 *    so honestly rather than inventing a status from a stale readback.
 * 2. Several slides claim it → keep the fullest (see `pickKeeper`) and delete
 *    the others, but ONLY when the keeper is complete AND the twin holds no
 *    more than the keeper does. A twin with content the keeper lacks is
 *    reported, never deleted: two half-charts are a puzzle for a human, and
 *    the wrong delete is unrecoverable.
 * 3. The keeper wears a banner but holds everything it should → the banner is
 *    a lie the timeout told; remove it. (An item that was deliberately skipped
 *    keeps its banner: there, the banner is the truth.)
 * 4. The keeper is a chart with at least `PARTIAL_CONTENT_THRESHOLD` of its
 *    shapes but no config tag → group + tag it, which is what makes it
 *    re-editable. This is the repair for "4 charts landed ungrouped".
 * 5. Slides in range that claim no item are reported as orphans, and deleted
 *    only if they are empty and `dropOrphanBlanks` says so.
 */
export function planReconcile(
  snapshots: SlideSnapshot[],
  expected: ExpectedItem[],
  opts: ReconcileOptions = {},
): ReconcilePlan {
  const actions: ReconcileAction[] = [];
  const verdicts: SlotVerdict[] = [];
  /** Charts whose tag state the readback could not establish either way. */
  let undetermined = 0;

  const { bySlot, unclaimed } = pairSlides(snapshots, expected, opts);
  for (const item of expected) {
    const judged = judgeItem(item, bySlot.get(item.slot) ?? [], actions);
    verdicts.push(judged.verdict);
    if (judged.undetermined) undetermined++;
  }
  const orphans = reportOrphans(unclaimed, opts, actions);
  orderActions(actions);
  return { actions, verdicts, orphans, summary: summarize(expected, verdicts, actions, orphans, undetermined) };
}

/**
 * One line per item, for the pane message and the run log — the honest version
 * of "Inserted 6 of 12", written from what the deck holds rather than from
 * what the run believed at the moment it gave up waiting.
 */
export function describeReconcile(plan: ReconcilePlan): string {
  const s = plan.summary;
  // On a host that cannot count a group's children, most of the complete ones are assumed (`SlotVerdict.measured`), and the
  // sentence says so.
  const bits = [
    s.assumed
      ? `${s.rendered} of ${s.items} complete (${s.assumed} assumed — the host would not count their shapes)`
      : `${s.rendered} of ${s.items} complete`,
  ];
  if (s.partial) bits.push(`${s.partial} partial`);
  if (s.wreckage) bits.push(`${s.wreckage} wreckage`);
  if (s.empty) bits.push(`${s.empty} empty`);
  if (s.lost) bits.push(`${s.lost} lost`);
  if (s.skipped) bits.push(`${s.skipped} skipped`);
  if (s.duplicates) bits.push(`${s.duplicates} duplicate slide${s.duplicates === 1 ? "" : "s"} removed`);
  if (s.falseStamps) bits.push(`${s.falseStamps} false NOT COMPLETE banner${s.falseStamps === 1 ? "" : "s"} cleared`);
  if (s.untagged) bits.push(`${s.untagged} chart${s.untagged === 1 ? "" : "s"} made re-editable again`);
  if (s.orphans) bits.push(`${s.orphans} orphan slide${s.orphans === 1 ? "" : "s"}`);
  if (s.undetermined)
    bits.push(`${s.undetermined} chart${s.undetermined === 1 ? "" : "s"} the host would not let us check`);
  return bits.join(" · ");
}
