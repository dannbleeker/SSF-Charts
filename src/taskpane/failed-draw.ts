import { appendTo } from "../core/agg";
import { HOST_STALLED_HELP, isTimeout, joinSentences } from "../render/host-deadline";
import { deleteShapesById, isStopped, mayNotMatchOf, untouchedOf, type UpdateWreckage } from "../render/powerpoint";
import { updateLeftOf, type EditTarget, type UpdateLeft } from "../render/render-types";
import { t, tn } from "./i18n";

/**
 * What the pane says about a redraw that failed AFTER it had deleted the chart.
 *
 * The pane prints a failure as "Failed: {error}", so these sentences are added to the error's own
 * message, the way the render layer's `sweepFailedDraw` adds "The partly drawn chart remains on the slide"
 * to a failed Insert. Update and Explode used to sweep quietly (a `console.warn`) and print only the host's
 * words, over a slide that still held the debris, or no chart at all.
 */
export function addToError(err: unknown, sentence: string): void {
  if (!err || typeof err !== "object") return;
  const e = err as { message?: unknown };
  try {
    e.message = joinSentences(String(e.message ?? ""), sentence);
  } catch {
    /* a frozen error: the console line is all that says so */
  }
}

const REFUSED_LOOKUP =
  "PowerPoint would not look up one of the chart's shapes, so the update did not finish. Try again.";

/** The host's refusal of a lookup of a shape by its id (`slide.shapes.getItem(id)`), as its message begins. */
const ID_REFUSAL = /^\s*InvalidParam passed to GetItem/i;

/** The sentence for a failure that was the host's refusal of an id lookup, or undefined for any other failure. */
export function refusedLookupSentence(err: unknown): string | undefined {
  const message = err && typeof err === "object" ? (err as { message?: unknown }).message : undefined;
  return typeof message === "string" && ID_REFUSAL.test(message) ? t(REFUSED_LOOKUP) : undefined;
}

/**
 * A failed Update whose error is the host's raw refusal of an id lookup: a sentence a person can read goes BEFORE the host's
 * words, which stay after it for whoever reports the failure. The sentence is the one the other refused reads use ("PowerPoint
 * would not ...", then what to do); anything the sweep appended to the message after the host's words stays after them.
 */
export function explainRefusedLookup(err: unknown): void {
  if (!err || typeof err !== "object") return;
  const e = err as { message?: unknown };
  try {
    const message = String(e.message ?? "");
    if (ID_REFUSAL.test(message)) e.message = `${t(REFUSED_LOOKUP)} | ${message}`;
  } catch {
    /* a frozen error: the host's words stand alone */
  }
}

/**
 * The sweep's "remains on the slide" sentences, by the error they were added to. A Stop prints `stopNote`, not the
 * error's message, so without this record the half-drawn chart a sweep could not clear stayed on the slide unsaid.
 */
const remainsOnError = new WeakMap<object, string[]>();

/** `addToError` for a sentence about what the sweep left on the slide: also kept for the Stop note (`remainsOf`). */
export function sayRemains(err: unknown, sentence: string): void {
  if (!sentence) return;
  if (err && typeof err === "object") appendTo(remainsOnError, err, sentence);
  addToError(err, sentence);
}

/**
 * What a failure that left the old chart ALONE says: nothing was changed, and how many shapes of the failed draw may still be on the
 * slide. The new chart is drawn beside the old one and the old one goes only once the new one is whole, so a stall, a lost batch, a
 * refused group or a Stop costs the user nothing but the wait.
 */
export function untouchedSentences(err: unknown, stopped = false): string[] {
  const u = untouchedOf(err);
  if (!u) return [];
  const said = [
    stopped
      ? t("Stopped — nothing was changed: the chart on the slide is as it was.")
      : t("Nothing was changed: the chart on the slide is as it was."),
  ];
  return [...said, ...failedDrawLeft(u)];
}

/** What a failed redraw left on the slide beside the chart: shapes it could not remove, and shapes it could not name. */
function failedDrawLeft(u: { stayed?: number; mayRemain: number }): string[] {
  const said: string[] = [];
  if (u.stayed)
    said.push(
      t("The partly drawn chart remains on the slide ({n} of its shapes could not be removed).", { n: u.stayed }),
    );
  if (u.mayRemain)
    said.push(
      u.mayRemain === 1
        ? t("Up to 1 shape from the failed draw may remain on the slide (PowerPoint did not confirm it was removed).")
        : t(
            "Up to {n} shapes from the failed draw may remain on the slide (PowerPoint did not confirm they were removed).",
            { n: u.mayRemain },
          ),
    );
  return said;
}

/**
 * What a failure that left the chart POSSIBLY HALF WRITTEN says: the shapes may no longer match the data, and what to do about it.
 * Said whenever an in-place write had started and a fresh read of the shapes did not prove them whole at either scene. Never "unchanged"
 * and never "nothing was changed": the write may have run on the slide whatever it answered.
 */
export function mayNotMatchSentences(err: unknown, stopped = false): string[] {
  const m = mayNotMatchOf(err);
  if (!m) return [];
  const mixed = m.state === "mixed";
  const said = [
    stopped
      ? mixed
        ? t(
            "Stopped part-way through the update: the chart on the slide may no longer match its data (some of its shapes are old and some new). Don't use it as it is. Press Update again (or Undo).",
          )
        : t(
            "Stopped part-way through the update: the chart on the slide may no longer match its data (PowerPoint would not say how far it got). Don't use it as it is. Press Update again (or Undo).",
          )
      : mixed
        ? t(
            "The chart on the slide may no longer match its data: PowerPoint stopped part-way through updating it, so some of its shapes are old and some new. Don't use it as it is. Press Update again (or Undo).",
          )
        : t(
            "The chart on the slide may no longer match its data: PowerPoint stopped part-way through updating it and would not say how far it got. Don't use it as it is. Press Update again (or Undo).",
          ),
  ];
  return [...said, ...failedDrawLeft(m)];
}

/**
 * Record what a failed draw may have left on the slide as the sweep's "remains" sentences (once), so they ride out beside a later rung's
 * success, which discards the failure's own message. Called as soon as the failure is caught.
 */
export function sayUntouchedRemains(err: unknown): void {
  const u = untouchedOf(err) ?? mayNotMatchOf(err);
  if (!u || (!u.mayRemain && !("stayed" in u && u.stayed)) || saidRemains.has(err as object)) return;
  saidRemains.add(err as object);
  for (const remains of [...untouchedSentences(err), ...mayNotMatchSentences(err)].slice(1)) sayRemains(err, remains);
}
const saidRemains = new WeakSet<object>();

/**
 * Put a sentence in the message of the error that ends the action, IN FRONT of any technical part (` | code=…`, ` | at=…`) the message
 * already carries: `errorLine` shows a person only the message and the sentences before the first technical part.
 */
export function sayBeforeDetails(err: unknown, sentence: string): void {
  if (!err || typeof err !== "object") return;
  const e = err as { message?: unknown };
  try {
    const message = String(e.message ?? "");
    const at = message.indexOf(" | ");
    e.message = at < 0 ? `${message} ${sentence}`.trim() : `${message.slice(0, at)} ${sentence}${message.slice(at)}`;
  } catch {
    /* a frozen error: the trace of the failure is what says so */
  }
}

/** The sentence about the slide added for a chart, by the error it was added to: a Stop prints `stopNote`, not the message. */
const ownSlideOnError = new WeakMap<object, string>();

/** `sayBeforeDetails` for what became of the added slide, also kept for the Stop note (`ownSlideOf`). */
export function sayOwnSlide(err: unknown, sentence: string): void {
  if (err && typeof err === "object") ownSlideOnError.set(err, sentence);
  sayBeforeDetails(err, sentence);
}

/** What became of the slide added for the chart that `err` ended, as a list for a note that is not the error's message. */
export function ownSlideOf(err: unknown): string[] {
  const said = err && typeof err === "object" ? ownSlideOnError.get(err) : undefined;
  return said ? [said] : [];
}

/**
 * What the Insert says of the slide it added for a chart ("put it on a slide of its own") when the draw onto it failed, from what
 * `takeBackAddedSlide` proved: taken out again, left empty, left holding shapes, or not known.
 */
export function ownSlideSentence(fate: "removed" | "empty" | "holds-shapes" | "unknown"): string {
  if (fate === "removed") return t("The slide that was added for the chart was empty and has been removed.");
  if (fate === "empty") return t("An empty slide was added for the chart and is still in the deck — delete it.");
  if (fate === "holds-shapes")
    return t("The slide that was added for the chart is still in the deck and holds some of its shapes — delete it.");
  return t("A slide was added for the chart and PowerPoint would not say whether it is still there — check the deck.");
}

/** The Insert drew on the slide the user had selected because the slide added for the chart never showed up in the deck. */
export function wentToTheSelectedSlideSentence(): string {
  return t(
    "The slide added for the chart did not show up in the deck, so the chart went on the slide you had selected. If the added slide is there, it is empty — delete it.",
  );
}

/** Add `Nothing was changed` (and what may remain) to the message of a failure that ends the action, once. */
export function sayUntouched(err: unknown): void {
  const u = untouchedOf(err) ?? mayNotMatchOf(err);
  if (!u || saidUntouched.has(err as object)) return;
  saidUntouched.add(err as object);
  sayUntouchedRemains(err);
  // Said either way, and never both: a chart that may be half written is not "as it was".
  const [changed] = mayNotMatchOf(err) ? mayNotMatchSentences(err, isStopped(err)) : untouchedSentences(err);
  if (changed) addToError(err, changed);
}
const saidUntouched = new WeakSet<object>();

/** Whether the run that threw `err` left shapes of a failed draw on the slide (said or only possible). */
export function leftOnSlideBy(err: unknown): boolean {
  const u = untouchedOf(err);
  return remainsOf(err).length > 0 || !!(u && (u.stayed || u.mayRemain));
}

/** What the sweep said still stays on the slide after the run that threw `err`, for a note that is not its message. */
export function remainsOf(err: unknown): string[] {
  return err && typeof err === "object" ? (remainsOnError.get(err) ?? []) : [];
}

/** What stays on the slide after a sweep, in the pane's words: shapes it could not remove, and shapes it could not name. */
function remainsSentences(unswept: number, unidentified: number, unconfirmed = 0): string[] {
  const said: string[] = [];
  // The sweep's delete went unanswered or could not be checked: they may be gone, and nothing says so.
  if (unconfirmed)
    said.push(
      unconfirmed === 1
        ? t("Up to 1 shape from the failed draw may remain on the slide (PowerPoint did not confirm it was removed).")
        : t(
            "Up to {n} shapes from the failed draw may remain on the slide (PowerPoint did not confirm they were removed).",
            {
              n: unconfirmed,
            },
          ),
    );
  if (unswept)
    said.push(
      t("The partly drawn chart remains on the slide ({n} of its shapes could not be removed).", { n: unswept }),
    );
  // Shapes the host committed and would not name, or that no evidence tied to the draw: not swept, and said so.
  if (unidentified)
    said.push(
      unidentified === 1
        ? t(
            "Up to 1 shape from the failed draw remains on the slide (it could not be identified, so it was not removed).",
          )
        : t(
            "Up to {n} shapes from the failed draw remain on the slide (they could not be identified, so they were not removed).",
            { n: unidentified },
          ),
    );
  return said;
}

/** Take the shapes a failed redraw left off the slide, and say so on `err` when some stay. */
export async function sweepWreckage(err: unknown, w: UpdateWreckage): Promise<void> {
  const report = { unconfirmed: 0 };
  const swept = w.strayIds.length ? await deleteShapesById(w.slideId, w.strayIds, report) : 0;
  if (w.strayIds.length)
    console.warn(`SSF Charts: swept ${swept} of ${w.strayIds.length} shapes left by the stalled redraw`);
  for (const sentence of remainsSentences(
    w.strayIds.length - swept - report.unconfirmed,
    w.unidentified ?? 0,
    report.unconfirmed,
  ))
    sayRemains(err, sentence);
}

/**
 * Sweep the wreckage of every stalled redraw of a deck-wide run and say, in one string, what stays, counted over all
 * of them: the shapes that could not be removed and the "up to N" that could not be identified. Same Scale logged
 * this and printed nothing.
 */
export async function sweepAllWreckage(wreckage: UpdateWreckage[]): Promise<string> {
  let unswept = 0;
  let unidentified = 0;
  let unconfirmed = 0;
  for (const w of wreckage) {
    const report = { unconfirmed: 0 };
    const swept = w.strayIds.length ? await deleteShapesById(w.slideId, w.strayIds, report) : 0;
    console.warn(`SSF Charts: swept ${swept} of ${w.strayIds.length} shapes left by a stalled redraw`);
    unswept += w.strayIds.length - swept - report.unconfirmed;
    unconfirmed += report.unconfirmed;
    unidentified += w.unidentified ?? 0;
  }
  return remainsSentences(unswept, unidentified, unconfirmed).join(" ");
}

/** What a note says about the shapes of a chart: the fields of `UpdateLeft`, and whether its config was saved (`EditTarget.lost`). */
export type LeftOfAChart = Partial<UpdateLeft> & { lost?: EditTarget["lost"] };

/** How many of a chart's shapes sit loose on the slide as the user would count them, and whether that is only a minimum. */
export interface LooseCount {
  n: number;
  atLeast: boolean;
}

/**
 * The loose shapes of one chart, counted as the user would count them on the slide.
 *
 * `looseShapes` is what the grouping left outside the anchor: a subset group's leftovers, or, for a chart no group
 * holds at all, every shape but the anchor. Whether the anchor is itself loose depends on what the settings tag did,
 * which only the target's `lost` knows. Saved (`lost` unset): the anchor is the chart, and it is not counted. Refused
 * (`no-config`): the anchor is one more loose shape and the count has it. Unconfirmed (`unknown-shape`): it may or may
 * not be, so the count is a minimum. A chart that was grouped has its group for an anchor, which is never loose.
 */
export function looseAsCounted(x: LeftOfAChart): LooseCount {
  const n = x.looseShapes ?? 0;
  if (!n || !x.looseUngrouped || !x.lost) return { n, atLeast: false };
  return x.lost === "no-config" ? { n: n + 1, atLeast: false } : { n, atLeast: true };
}

/** "N shapes could not be grouped ...", worded for one and for several, and for a count that is a minimum. */
function looseSentence({ n, atLeast }: LooseCount): string {
  if (atLeast)
    return n === 1
      ? t("At least 1 shape could not be grouped and sits loose on the slide — move or delete it together.")
      : t("At least {n} shapes could not be grouped and sit loose on the slide — move or delete them together.", { n });
  return n === 1
    ? t("1 shape could not be grouped and sits loose on the slide — move or delete it together.")
    : t("{n} shapes could not be grouped and sit loose on the slide — move or delete them together.", {
        n,
      });
}

/** The sentence about a chart's loose shapes, or none when there are none. */
export function looseSaid(x: LeftOfAChart): string[] {
  const loose = looseAsCounted(x);
  return loose.n ? [looseSentence(loose)] : [];
}

/**
 * What a run has to say about the shapes of the old chart that it did not take off the slide: an ungrouped chart
 * with no saved list of parts loses only its anchor, and Update never deletes a shape nobody listed, so the rest of
 * the old chart stays beside the new one.
 */
export function shapesLeftSentences(next: LeftOfAChart, ofSeveralCharts = false, ofAPicture = false): string[] {
  return shapesLeft(next, ofSeveralCharts, looseAsCounted(next), ofAPicture);
}

/** Whether the old chart is, or may be, still on the slide: a note that says so must not send the person to Undo for it. */
export const oldMayStay = (x: LeftOfAChart): boolean => !!(x.oldNotRemoved || x.oldUnconfirmed);

/** `shapesLeftSentences` with the loose count already worked out (a deck-wide run counts each chart's own, then adds them). */
function shapesLeft(
  next: Partial<UpdateLeft>,
  ofSeveralCharts: boolean,
  loose: LooseCount,
  ofAPicture = false,
): string[] {
  const said: string[] = [];
  // PowerPoint took the delete and the old chart is still there, under the new one. Nothing more is deleted.
  // Named by a listing that is not proven whole (`oldUnconfirmed` too): a minimum, and nothing is said of the rest but that it is unconfirmed.
  if (next.oldNotRemoved && next.oldUnconfirmed)
    said.push(
      next.oldNotRemoved === 1
        ? t(
            "At least 1 old shape could not be removed, and PowerPoint did not confirm the rest were — delete it by hand and check the slide.",
          )
        : t(
            "At least {n} old shapes could not be removed, and PowerPoint did not confirm the rest were — delete those by hand and check the slide.",
            { n: next.oldNotRemoved },
          ),
    );
  else if (next.oldNotRemoved && ofAPicture) said.push(t("The old picture could not be removed — delete it by hand."));
  else if (next.oldNotRemoved)
    said.push(
      next.oldNotRemoved === 1
        ? t("1 old shape could not be removed — delete it by hand.")
        : t("{n} old shapes could not be removed — delete them by hand.", {
            n: next.oldNotRemoved,
          }),
    );
  // The estimate and the count of what was kept are one sentence: either way the old chart's shapes stayed.
  const left = (next.leftBehind ?? 0) + (next.leftKept ?? 0);
  // On ONE chart a count AND "could not be counted" is one fact, not two: some are known to be there and there may be more.
  // Said once. Over several charts (`shapesLeftIn`) they are about different charts and each stands.
  const more = !!next.leftBehindUnknown && !next.oldUnconfirmed && !ofSeveralCharts;
  if (left && more)
    said.push(
      t(
        "At least {n} other old shapes could not be identified and were left on the slide, and there may be more — check the slide.",
        { n: left },
      ),
    );
  else if (left)
    said.push(
      left === 1
        ? t("1 other old shape could not be identified and was left on the slide.")
        : t("{n} other old shapes could not be identified and were left on the slide.", { n: left }),
    );
  // The delete was not verified: the old chart itself may still be there, which covers its other shapes too.
  if (next.oldUnconfirmed) {
    if (!next.oldNotRemoved)
      said.push(
        ofAPicture
          ? t(
              "PowerPoint did not confirm the old picture was removed, so it may still be on the slide under the new shapes — check the slide.",
            )
          : t(
              "PowerPoint did not confirm the old shapes were removed, so they may still be on the slide — check the slide.",
            ),
      );
  } else if (next.leftBehindUnknown && !(more && left))
    said.push(t("Other old shapes could not be counted, and some may still be on the slide — check the slide."));
  if (next.partsUnlisted)
    said.push(
      ofSeveralCharts
        ? t(
            "PowerPoint would not save the lists of some charts' shapes, so the next Update will leave their old shapes beside the new charts.",
          )
        : t(
            "PowerPoint would not save the list of this chart's shapes, so the next Update will leave the old shapes beside the new chart.",
          ),
    );
  // Only when it did not say it would: a write the host never answered may have landed.
  else if (next.partsUnlistedUnknown)
    said.push(
      ofSeveralCharts
        ? t(
            "PowerPoint did not confirm the lists of some charts' shapes were saved, so the next Update may leave their old shapes beside the new charts.",
          )
        : t(
            "PowerPoint did not confirm the list of this chart's shapes was saved, so the next Update may leave the old shapes beside the new chart.",
          ),
    );
  // A first draw PowerPoint showed late stays beside the chart that was drawn again: two copies, said and never "Done.".
  if (next.secondCopy)
    said.push(
      next.secondCopy === 1
        ? t("PowerPoint kept 1 extra shape on the slide (a second copy) — delete it by hand.")
        : t("PowerPoint kept {n} extra shapes on the slide (a second copy) — delete them by hand.", {
            n: next.secondCopy,
          }),
    );
  // The picture PowerPoint refused left its rectangle behind (or no listing could say it did not).
  if (next.pictureLeft)
    said.push(
      next.pictureLeft === 1
        ? t("PowerPoint refused the picture and left 1 shape of it on the slide — delete it by hand.")
        : t("PowerPoint refused the picture and left {n} shapes of it on the slide — delete them by hand.", {
            n: next.pictureLeft,
          }),
    );
  else if (next.pictureLeftUnknown)
    said.push(
      t(
        "PowerPoint refused the picture, and did not confirm its shape was removed, so one may still be on the slide — check the slide.",
      ),
    );
  // The new chart's group holds only the shapes PowerPoint named: the rest sit beside it, loose.
  if (loose.n) said.push(looseSentence(loose));
  return said;
}

/** The fields of every target in `xs` added up: a count is summed, a flag is true when any has it. */
function totalLeft(xs: Partial<UpdateLeft>[]): Partial<UpdateLeft> {
  const out: Record<string, number | true> = {};
  for (const x of xs)
    for (const [k, v] of Object.entries(updateLeftOf(x)))
      out[k] = typeof v === "number" ? ((out[k] as number | undefined) ?? 0) + v : true;
  return out as Partial<UpdateLeft>;
}

/** `shapesLeftSentences` for the targets of a deck-wide run, counted together. */
export function shapesLeftIn(targets: LeftOfAChart[]): string {
  // Each chart's loose shapes are counted by what ITS settings tag did, before the targets are added up: a minimum anywhere is a minimum.
  const looseOf = targets.map(looseAsCounted);
  const loose = { n: looseOf.reduce((sum, c) => sum + c.n, 0), atLeast: looseOf.some((c) => c.atLeast) };
  // A chart that carries both a count and "could not be counted" says it once (see `shapesLeftSentences`), apart from the rest.
  const counted = (x: (typeof targets)[number]) => (x.leftBehind ?? 0) + (x.leftKept ?? 0) > 0;
  const onOneChart = targets.filter((x) => x.leftBehindUnknown && !x.oldUnconfirmed && counted(x));
  // Said once for all of them, with the sum: the same sentence per chart would repeat itself.
  const merged = onOneChart.length
    ? shapesLeftSentences({
        leftBehind: onOneChart.reduce((sum, x) => sum + (x.leftBehind ?? 0), 0),
        leftKept: onOneChart.reduce((sum, x) => sum + (x.leftKept ?? 0), 0),
        leftBehindUnknown: true,
      })
    : [];
  targets = targets.map((x) =>
    onOneChart.includes(x) ? { ...x, leftBehind: undefined, leftKept: undefined, leftBehindUnknown: undefined } : x,
  );
  // Summed over the charts, field by field, over EVERY field of `UpdateLeft`: a count adds up, a flag is true if any chart has it.
  const rest = shapesLeft(totalLeft(targets), targets.length > 1, loose);
  return [...merged, ...rest].join(" ");
}

/**
 * The lead sentence of a note about a redraw that failed after its delete: what happened to the OLD chart. "Removed" is
 * true only when the slide's listing, read behind the delete, no longer held its shapes. A host that ignores `delete()`
 * throws nothing, so a Stop or a stall that follows leaves the old chart on the slide, whole (`oldNoneRemoved`) or in
 * part (`oldNotRemoved`), and saying it was removed would send the user looking for it in Undo. `stopped` words it for a
 * Stop, whose note is not the error's message.
 */
export function chartGoneSentence(w: UpdateWreckage | undefined, stopped: boolean): string {
  if (w?.hostTimedOut) return timedOutGoneSentence(w, stopped);
  if (w?.oldNoneRemoved)
    return stopped
      ? t("Stopped — the chart was not redrawn, and PowerPoint did not remove the old one: it is still on the slide.")
      : t("The chart was not redrawn, and PowerPoint did not remove the old one: it is still on the slide.");
  // A listing that named some of the old shapes and is not proven whole: those stay, of the rest nothing is known, so no part is said
  // to have been removed and Undo is not promised for one.
  if (w?.oldNotRemoved && w.oldUnconfirmed) return atLeastStillThere(w.oldNotRemoved, stopped);
  if (w?.oldNotRemoved) return partStillThere(w.oldNotRemoved, stopped);
  // The listing behind the delete could not say: neither "removed" nor "still there" is known, so neither is said. Undo is
  // offered for what MAY have gone, and not as a promise.
  if (w?.oldUnconfirmed)
    return stopped
      ? t(
          "Stopped — the chart was not redrawn, and PowerPoint did not confirm the old chart was removed, so it may still be on the slide — check the slide. If it was removed, Undo (Ctrl+Z) restores it.",
        )
      : t(
          "The chart was not redrawn, and PowerPoint did not confirm the old chart was removed, so it may still be on the slide — check the slide. If it was removed, Undo (Ctrl+Z) restores it.",
        );
  return stopped
    ? t("Stopped — the chart was removed and not redrawn. Undo (Ctrl+Z) restores it.")
    : t("The chart was removed and not redrawn. Undo (Ctrl+Z) restores it.");
}

/** "At least n shapes of the old chart are still on the slide": a listing that is not whole named n of them (one is singular). */
function atLeastStillThere(n: number, stopped: boolean): string {
  if (n === 1)
    return stopped
      ? t(
          "Stopped — the chart was not redrawn. At least 1 shape of the old chart is still on the slide, and PowerPoint did not confirm the rest were removed — delete it by hand and check the slide. If any of it was removed, Undo (Ctrl+Z) restores it.",
        )
      : t(
          "The chart was not redrawn. At least 1 shape of the old chart is still on the slide, and PowerPoint did not confirm the rest were removed — delete it by hand and check the slide. If any of it was removed, Undo (Ctrl+Z) restores it.",
        );
  return stopped
    ? t(
        "Stopped — the chart was not redrawn. At least {n} shapes of the old chart are still on the slide, and PowerPoint did not confirm the rest were removed — delete those by hand and check the slide. If any of it was removed, Undo (Ctrl+Z) restores it.",
        { n },
      )
    : t(
        "The chart was not redrawn. At least {n} shapes of the old chart are still on the slide, and PowerPoint did not confirm the rest were removed — delete those by hand and check the slide. If any of it was removed, Undo (Ctrl+Z) restores it.",
        { n },
      );
}

/** "PowerPoint removed only part of the old chart: n of its shapes are still on the slide" (one is singular). */
function partStillThere(n: number, stopped: boolean): string {
  if (n === 1)
    return stopped
      ? t(
          "Stopped — the chart was not redrawn. PowerPoint removed only part of the old chart: 1 of its shapes is still on the slide — delete it by hand. Undo (Ctrl+Z) restores the part that was removed.",
        )
      : t(
          "The chart was not redrawn. PowerPoint removed only part of the old chart: 1 of its shapes is still on the slide — delete it by hand. Undo (Ctrl+Z) restores the part that was removed.",
        );
  return stopped
    ? t(
        "Stopped — the chart was not redrawn. PowerPoint removed only part of the old chart: {n} of its shapes are still on the slide — delete them by hand. Undo (Ctrl+Z) restores the part that was removed.",
        { n },
      )
    : t(
        "The chart was not redrawn. PowerPoint removed only part of the old chart: {n} of its shapes are still on the slide — delete them by hand. Undo (Ctrl+Z) restores the part that was removed.",
        { n },
      );
}

/**
 * What the user can do when PowerPoint stopped answering: the host can lose changes it had already acknowledged, and a page that
 * crashed or hangs is mended by a refresh. Ends the note of every action that failed on a timeout: through the wreckage sentences
 * when the action had deleted something (`UpdateWreckage.hostTimedOut`), through `addStalledHelpOnce` when it had not.
 */
export function hostStalledHelp(): string {
  return t(
    "PowerPoint stopped answering. If it shows an error or stays unresponsive, refresh the page, then check the slide.",
  );
}

/**
 * Add `hostStalledHelp` to an error that is PowerPoint not answering, unless the message already carries it (the wreckage
 * sentences, or an Insert, said it) or the error is not a timeout. An action that timed out before it deleted anything has no
 * wreckage to say it through, and its note was only "did not respond while ...".
 */
export function addStalledHelpOnce(err: unknown): void {
  if (!isTimeout(err)) return;
  const message = String((err as { message?: unknown }).message ?? "");
  if (message.includes(hostStalledHelp()) || message.includes(HOST_STALLED_HELP)) return;
  addToError(err, hostStalledHelp());
}

/**
 * `chartGoneSentence` for a failure that was PowerPoint not answering. The old chart's shapes were read off a listing taken AFTER the
 * silence (`judgeOldChartAfterFailure`), so the same four facts are said, but with no promise of Undo: what the host acknowledged
 * before it stopped answering may not have been kept, so Ctrl+Z restores nothing that can be relied on. `hostStalledHelp` says what helps.
 */
function timedOutGoneSentence(w: UpdateWreckage, stopped: boolean): string {
  const said = timedOutLead(w);
  return stopped ? `${t("Stopped.")} ${said}` : said;
}

function timedOutLead(w: UpdateWreckage): string {
  if (w.oldNoneRemoved)
    return t("The chart was not redrawn, and PowerPoint did not remove the old one: it is still on the slide.");
  if (w.oldNotRemoved && w.oldUnconfirmed)
    return w.oldNotRemoved === 1
      ? t(
          "The chart was not redrawn. At least 1 shape of the old chart is still on the slide, and PowerPoint did not confirm the rest were removed — delete it by hand and check the slide.",
        )
      : t(
          "The chart was not redrawn. At least {n} shapes of the old chart are still on the slide, and PowerPoint did not confirm the rest were removed — delete those by hand and check the slide.",
          { n: w.oldNotRemoved },
        );
  if (w.oldNotRemoved)
    return w.oldNotRemoved === 1
      ? t(
          "The chart was not redrawn. PowerPoint removed only part of the old chart: 1 of its shapes is still on the slide — delete it by hand.",
        )
      : t(
          "The chart was not redrawn. PowerPoint removed only part of the old chart: {n} of its shapes are still on the slide — delete them by hand.",
          { n: w.oldNotRemoved },
        );
  if (w.oldUnconfirmed)
    return t(
      "The chart was not redrawn, and PowerPoint did not confirm the old chart was removed, so it may still be on the slide — check the slide.",
    );
  return t("The chart was removed and not redrawn.");
}

/**
 * The sentences of a note about a redraw that failed after its delete: what happened to the OLD chart, then what of it stays.
 * The wreckage is read whole (`updateLeftOf`), so a field added to `UpdateLeft` that it carries is said; the two the lead sentence
 * already says (`oldNotRemoved`, `oldUnconfirmed`) are left out of the second half so no fact is said twice.
 */
export function chartGoneSentences(w: UpdateWreckage | undefined, stopped: boolean): string[] {
  const { oldNotRemoved: _said, oldUnconfirmed: _alsoSaid, ...stays } = updateLeftOf(w);
  return [
    chartGoneSentence(w, stopped),
    ...shapesLeftSentences(stays),
    ...(w?.hostTimedOut ? [hostStalledHelp()] : []),
  ];
}

/**
 * What a deck-wide run says of the charts whose redraw failed, from what each one's wreckage read off the slide's listing
 * behind its delete: "empty" only for a chart whose old shapes all went, "unchanged" for one the host ignored the delete of
 * (`oldNoneRemoved`), and a count of what stays for one it took only part of (`oldNotRemoved`). A chart with no wreckage
 * (the redraw failed before it reached its delete) counts as empty, as it always did. A chart counted as empty that left
 * shapes of its old chart on the slide (`leftBehind`, `leftBehindUnknown`) says them, summed, after the "empty" sentence.
 */
export function failedChartsSentences(all: (UpdateWreckage | undefined)[]): string[] {
  // Charts whose redraw failed because PowerPoint stopped answering are said apart, with no promise of Undo (`timedOutChartsSentences`).
  const failed = all.filter((w) => !w?.hostTimedOut);
  const stalled = all.filter((w): w is UpdateWreckage => !!w?.hostTimedOut);
  const kept = failed.filter((w) => w?.oldNoneRemoved).length;
  const part = failed.filter((w) => w?.oldNotRemoved && !w.oldNoneRemoved && !w.oldUnconfirmed);
  // Named by a listing not proven whole: at least that many stay, and of the rest nothing is known.
  const atLeast = failed.filter((w) => w?.oldNotRemoved && w.oldUnconfirmed && !w.oldNoneRemoved);
  // A chart whose delete could not be confirmed is neither empty nor unchanged: it may be either.
  const unsure = failed.filter((w) => w?.oldUnconfirmed && !w.oldNoneRemoved && !w.oldNotRemoved).length;
  const empty = failed.length - kept - part.length - atLeast.length - unsure;
  const said: string[] = [];
  if (empty)
    said.push(
      tn(
        empty,
        "1 chart is now empty; undo (Ctrl+Z) restores it.",
        "{n} charts are now empty; undo (Ctrl+Z) restores them.",
        { n: empty },
      ),
    );
  // "Empty" is true of the anchor and false of the rest: an ungrouped chart with no list of parts lost only its anchor, and the
  // other shapes of the old chart stay (`leftBehind`, or `leftBehindUnknown`). Said for the charts counted as empty only; a chart
  // the host did not (fully) delete already says its old shapes are still on the slide.
  const emptied = failed.filter((w) => !w?.oldNoneRemoved && !w?.oldNotRemoved && !w?.oldUnconfirmed);
  const left = shapesLeftIn(emptied.flatMap((w) => (w ? [w] : [])));
  if (left) said.push(left);
  if (unsure)
    said.push(
      tn(
        unsure,
        "1 chart was not redrawn, and PowerPoint did not confirm its old chart was removed, so it may still be on the slide — check the slide. Where it was removed, Undo (Ctrl+Z) restores it.",
        "{n} charts were not redrawn, and PowerPoint did not confirm each old chart was removed, so they may still be on the slide — check the slides. Where one was removed, Undo (Ctrl+Z) restores it.",
        { n: unsure },
      ),
    );
  if (kept)
    said.push(
      tn(
        kept,
        "1 chart was not redrawn and is unchanged: PowerPoint did not remove the old shapes, so they are still on the slide.",
        "{n} charts were not redrawn and are unchanged: PowerPoint did not remove the old shapes, so they are still on the slide.",
        { n: kept },
      ),
    );
  if (atLeast.length) {
    const shapes = atLeast.reduce((sum, w) => sum + (w?.oldNotRemoved ?? 0), 0);
    said.push(
      shapes === 1
        ? tn(
            atLeast.length,
            "1 chart was not redrawn: at least 1 shape of its old chart is still on the slide, and PowerPoint did not confirm the rest were removed — delete it by hand and check the slides. Where any was removed, Undo (Ctrl+Z) restores it.",
            "{n} charts were not redrawn: at least 1 shape of their old charts is still on the slide, and PowerPoint did not confirm the rest were removed — delete it by hand and check the slides. Where any was removed, Undo (Ctrl+Z) restores it.",
            { n: atLeast.length },
          )
        : tn(
            atLeast.length,
            "1 chart was not redrawn: at least {shapes} shapes of its old chart are still on the slide, and PowerPoint did not confirm the rest were removed — delete those by hand and check the slides. Where any was removed, Undo (Ctrl+Z) restores it.",
            "{n} charts were not redrawn: at least {shapes} shapes of their old charts are still on the slide, and PowerPoint did not confirm the rest were removed — delete those by hand and check the slides. Where any was removed, Undo (Ctrl+Z) restores it.",
            { n: atLeast.length, shapes },
          ),
    );
  }
  if (part.length) {
    const shapes = part.reduce((sum, w) => sum + (w?.oldNotRemoved ?? 0), 0);
    said.push(
      shapes === 1
        ? tn(
            part.length,
            "1 chart was not redrawn and PowerPoint removed only part of its old chart: 1 of its shapes is still on the slide — delete it by hand. Undo (Ctrl+Z) restores the part that was removed.",
            "{n} charts were not redrawn and PowerPoint removed only part of each old chart: 1 shape in all is still on the slide — delete it by hand. Undo (Ctrl+Z) restores the part that was removed.",
            { n: part.length },
          )
        : tn(
            part.length,
            "1 chart was not redrawn and PowerPoint removed only part of its old chart: {shapes} of its shapes are still on the slide — delete them by hand. Undo (Ctrl+Z) restores the part that was removed.",
            "{n} charts were not redrawn and PowerPoint removed only part of each old chart: {shapes} shapes in all are still on the slide — delete them by hand. Undo (Ctrl+Z) restores the part that was removed.",
            { n: part.length, shapes },
          ),
    );
  }
  return [...said, ...timedOutChartsSentences(stalled)];
}

/**
 * What a deck-wide run says of the charts whose redraw failed because PowerPoint stopped answering: the old chart's shapes were read
 * off a listing taken after the silence, so a chart is "removed" only when that listing was whole and did not name it. Undo is not
 * promised for any of them, and what helps is said once at the end.
 */
function timedOutChartsSentences(stalled: UpdateWreckage[]): string[] {
  if (!stalled.length) return [];
  const said: string[] = [];
  const gone = stalled.filter((w) => !w.oldNoneRemoved && !w.oldNotRemoved && !w.oldUnconfirmed);
  const kept = stalled.filter((w) => w.oldNoneRemoved);
  const unsure = stalled.length - gone.length - kept.length;
  if (gone.length)
    said.push(
      tn(gone.length, "1 chart was removed and not redrawn.", "{n} charts were removed and not redrawn.", {
        n: gone.length,
      }),
    );
  const left = shapesLeftIn(gone);
  if (left) said.push(left);
  if (kept.length)
    said.push(
      tn(
        kept.length,
        "1 chart was not redrawn and is unchanged: PowerPoint did not remove the old shapes, so they are still on the slide.",
        "{n} charts were not redrawn and are unchanged: PowerPoint did not remove the old shapes, so they are still on the slide.",
        { n: kept.length },
      ),
    );
  if (unsure)
    said.push(
      tn(
        unsure,
        "1 chart was not redrawn, and some or all of its old chart may still be on the slide — check the slides.",
        "{n} charts were not redrawn, and some or all of each old chart may still be on the slide — check the slides.",
        { n: unsure },
      ),
    );
  return [...said, hostStalledHelp()];
}

/**
 * The chart is gone from the slide and was not drawn again: `err` says so, and that Undo brings it back. A Stop words its
 * own. An ungrouped chart with no list of parts lost only its anchor, so `w` (the wreckage) says how many of its other
 * shapes stay, in the words of an Update that redrew.
 */
export function sayChartRemoved(err: unknown, w?: UpdateWreckage): void {
  if (isStopped(err)) return;
  for (const sentence of chartGoneSentences(w, false)) addToError(err, sentence);
}

/** The fields of `UpdateLeft` an Insert says in its own words (and its own batch counters), so `insertRestOf` leaves them out. */
const INSERT_SAYS_ITSELF = new Set<keyof UpdateLeft>([
  "partsUnlisted",
  "partsUnlistedUnknown",
  "looseShapes",
  "looseUngrouped",
]);

/**
 * Every field of `UpdateLeft` that `x` carries and an Insert does not say itself: read as the whole record (`updateLeftOf`), so a
 * field added to the interface reaches the Insert's note and the batch's without either layer being edited.
 */
export function insertRestOf(x: Partial<UpdateLeft> | undefined): Partial<UpdateLeft> {
  const rest: Record<string, unknown> = { ...updateLeftOf(x) };
  for (const k of INSERT_SAYS_ITSELF) delete rest[k];
  return rest as Partial<UpdateLeft>;
}

/**
 * What an Insert says beyond its own result of the picture it was handed and the shapes it left: shapes drawn where a picture was
 * asked for (said unless the sentence about the refused rectangle already says the picture was refused), and the rest of `UpdateLeft`.
 */
export function insertLeftSentences(left: Partial<UpdateLeft> | undefined, pictureRefused: boolean): string[] {
  const refused =
    pictureRefused && !left?.pictureLeft && !left?.pictureLeftUnknown
      ? [t("PowerPoint refused the picture, so it was drawn as shapes instead.")]
      : [];
  return [...refused, ...shapesLeftSentences(insertRestOf(left))];
}

/** What the user is told when blank slides the add-in used while drawing could not be removed (`takeStrayScratchSlides`). */
export function strayScratchSentence(stray: { count: number; last: boolean }): string {
  if (stray.count > 1)
    return t("{n} blank slides the add-in used while drawing could not be removed; delete them by hand.", {
      n: stray.count,
    });
  return stray.last
    ? t("A blank slide the add-in used while drawing could not be removed. It is the last slide; delete it by hand.")
    : t("A blank slide the add-in used while drawing could not be removed; delete it by hand.");
}
