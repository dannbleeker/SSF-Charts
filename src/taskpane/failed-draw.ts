import { appendTo, pushAll } from "../core/agg";
import { HOST_STALLED_HELP, isTimeout, joinSentences } from "../render/host-deadline";
import {
  isStopped,
  mayNotMatchOf,
  takeBackAddedSlide,
  takeChartWentToTheSelectedSlide,
  untouchedOf,
} from "../render/powerpoint";
import type { OwnSlideFate } from "../render/own-slide";
import { updateLeftOf, type EditTarget, type UpdateLeft } from "../render/render-types";
import { t, tn } from "./i18n";

/**
 * Sentences added to a failed action's error. The pane prints a failure as "Failed: {error}", so these join the error's own message,
 * the way the render layer's `sweepFailedDraw` adds "The partly drawn chart remains on the slide" to a failed Insert.
 */
function addToError(err: unknown, sentence: string): void {
  if (!err || typeof err !== "object") return;
  const e = err as { message?: unknown };
  try {
    e.message = joinSentences(String(e.message ?? ""), sentence);
  } catch {
    /* a frozen error: the console line is all that says so */
  }
}

const REFUSED_LOOKUP = "PowerPoint would not look up one of the chart's shapes, so the update did not finish.";

/** The host's refusal of a lookup of a shape by its id (`slide.shapes.getItem(id)`), as its message begins. */
const ID_REFUSAL = /^\s*InvalidParam passed to GetItem/i;

/** The sentence for a failure that was the host's refusal of an id lookup, then `again` (what to do), or undefined for any other failure. */
export function refusedLookupSentence(err: unknown, again: string): string | undefined {
  const message = err && typeof err === "object" ? (err as { message?: unknown }).message : undefined;
  return typeof message === "string" && ID_REFUSAL.test(message) ? `${t(REFUSED_LOOKUP)} ${again}` : undefined;
}

/**
 * A failed Update whose error is the host's raw refusal of an id lookup: a sentence a person can read goes BEFORE the host's
 * words, which stay after it for whoever reports the failure. The sentence is the one the other refused reads use ("PowerPoint
 * would not ...", then what to do); anything the sweep appended to the message after the host's words stays after them.
 */
export function explainRefusedLookup(err: unknown, again: string): void {
  if (!err || typeof err !== "object") return;
  const e = err as { message?: unknown };
  try {
    const message = String(e.message ?? "");
    if (ID_REFUSAL.test(message)) e.message = `${t(REFUSED_LOOKUP)} ${again} | ${message}`;
  } catch {
    /* a frozen error: the host's words stand alone */
  }
}

/** The sweep's "remains on the slide" sentences, by the error they were added to: a Stop prints `stopNote`, not the message. */
const remainsOnError = new WeakMap<object, string[]>();

/** `addToError` for a sentence about what the sweep left on the slide: also kept for the Stop note (`remainsOf`). */
export function sayRemains(err: unknown, sentence: string): void {
  if (!sentence) return;
  if (err && typeof err === "object") appendTo(remainsOnError, err, sentence);
  addToError(err, sentence);
}

/**
 * What a failure that left the old chart ALONE says: nothing was changed, and how many shapes of the failed draw may still be on the
 * slide. The old chart goes only once the new one is whole, so a stall, a lost batch, a refused group or a Stop costs only the wait.
 */
export function untouchedSentences(err: unknown, stopped = false): string[] {
  const u = untouchedOf(err);
  if (!u) return [];
  // With shapes of the failed draw beside it, only the chart is as it was: "nothing was changed" would deny the shapes.
  const beside = !!(u.stayed || u.mayRemain);
  const said = [
    stopped
      ? // After a lead that says charts WERE changed ("Rescaled 1 of 3 charts."), this is about the chart it was drawing.
        stopLeadOf(err).length
        ? t("Stopped — the chart it was drawing is as it was.")
        : beside
          ? t("Stopped — the chart on the slide is as it was.")
          : t("Stopped — nothing was changed: the chart on the slide is as it was.")
      : beside
        ? t("The chart on the slide is as it was.")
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

const pressedOnError = new WeakMap<object, string>();

/** The control a run was started from, when it is not Update chart: the error says "Press Same scale again", not "Press Update chart again". */
export function sayPressed(err: unknown, control: "Same scale" | "Explode to native shapes"): void {
  if (err && typeof err === "object") pressedOnError.set(err, control);
}

const ofLeftChart = new WeakSet<object>();

/** The run was of a chart the pane has left since: what is said of the error names that chart, and does not send the person to Update chart, which is another chart's now. */
export function markOfLeftChart(err: unknown): void {
  if (err && typeof err === "object") ofLeftChart.add(err);
}

export const isOfLeftChart = (err: unknown): boolean => !!err && typeof err === "object" && ofLeftChart.has(err);

/** The name of the control to press again, as it is on the button. */
function pressedOn(err: unknown): string {
  return t((err && typeof err === "object" ? pressedOnError.get(err) : undefined) ?? "Update chart");
}

/**
 * What a failure that left the chart POSSIBLY HALF WRITTEN says: the shapes may no longer match the data, and what to do about it.
 * Never "unchanged" or "nothing was changed": the write may have run on the slide whatever it answered.
 */
export function mayNotMatchSentences(err: unknown, stopped = false): string[] {
  const m = mayNotMatchOf(err);
  if (!m) return [];
  const mixed = m.state === "mixed";
  const said = stopped
    ? mixed
      ? t(
          "Stopped part-way through the update: the chart on the slide may no longer match its data (some of its shapes are old and some new). Don't use it as it is.",
        )
      : t(
          "Stopped part-way through the update: the chart on the slide may no longer match its data (PowerPoint would not say how far it got). Don't use it as it is.",
        )
    : mixed
      ? t(
          "The chart on the slide may no longer match its data: PowerPoint stopped part-way through updating it, so some of its shapes are old and some new. Don't use it as it is.",
        )
      : t(
          "The chart on the slide may no longer match its data: PowerPoint stopped part-way through updating it and would not say how far it got. Don't use it as it is.",
        );
  const again = isOfLeftChart(err)
    ? t("Select it on the slide and press Edit it, then Update chart (or Undo).")
    : t("Press {control} again (or Undo).", { control: pressedOn(err) });
  return [`${said} ${again}`, ...failedDrawLeft(m)];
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
function sayBeforeDetails(err: unknown, sentence: string): void {
  if (!err || typeof err !== "object") return;
  const e = err as { message?: unknown };
  try {
    const message = String(e.message ?? "");
    const at = message.indexOf(" | ");
    // A message that ends in no mark ("Failed: host refused a queued command") gets one before the sentence, so they do not run together.
    const head = at < 0 ? message : message.slice(0, at);
    const joined = `${head}${/[.!?:]$/.test(head.trimEnd()) || !head ? " " : ". "}${sentence}`.trim();
    e.message = at < 0 ? joined : `${joined}${message.slice(at)}`;
  } catch {
    /* a frozen error: the trace of the failure is what says so */
  }
}

/** An action that failed before it wrote anything says so, in front of the technical part of the error. */
export function sayNothingChanged(err: unknown): void {
  sayBeforeDetails(err, t("Nothing was changed."));
}

/** The sentence about the slide added for a chart, by the error it was added to: a Stop prints `stopNote`, not the message. */
const ownSlideOnError = new WeakMap<object, string[]>();

/** `sayBeforeDetails` for what became of the added slide, also kept for the Stop note (`ownSlideOf`). */
export function sayOwnSlide(err: unknown, sentence: string): void {
  if (err && typeof err === "object") ownSlideOnError.set(err, [sentence, ...(ownSlideOnError.get(err) ?? [])]);
  sayBeforeDetails(err, sentence);
}

const stopLeadOnError = new WeakMap<object, string[]>();

/** A sentence the Stop note opens with: how far a batch or a Same scale got before it was stopped, and what it left behind. */
export function sayOnStop(err: unknown, sentence: string): void {
  if (sentence && err && typeof err === "object") appendTo(stopLeadOnError, err, sentence);
}

/** What `sayOnStop` put on the error that ended the action, as a list for the Stop note. */
export function stopLeadOf(err: unknown): string[] {
  return (err && typeof err === "object" ? stopLeadOnError.get(err) : undefined) ?? [];
}

/** What became of the slide added for the chart that `err` ended, as a list for a note that is not the error's message. */
export function ownSlideOf(err: unknown): string[] {
  return (err && typeof err === "object" ? ownSlideOnError.get(err) : undefined) ?? [];
}

/**
 * What the Insert says of the slide it added for a chart ("put it on a slide of its own") when the draw onto it failed, from what
 * `takeBackAddedSlide` proved: taken out again, left empty, left holding shapes, or not known.
 */
function ownSlideSentence(fate: OwnSlideFate): string {
  if (fate === "removed") return t("The slide that was added for the chart was empty and has been removed.");
  if (fate === "empty") return t("An empty slide was added for the chart and is still in the deck — delete it.");
  if (fate === "holds-shapes")
    return t("The slide that was added for the chart is still in the deck and holds some of its shapes — delete it.");
  return t("A slide was added for the chart and may still be in the deck — check the deck.");
}

/**
 * What a draw that failed or was stopped owes the slide added for its chart: taken back out when it is proved ours and empty, unless
 * the chart had gone on to the selected slide, which a throwing exit has to say as much as a landed chart does.
 */
export async function ownSlideAfterFailure(
  ownSlideId: string,
): Promise<{ fate: OwnSlideFate | "elsewhere"; said: string }> {
  if (takeChartWentToTheSelectedSlide())
    return {
      fate: "elsewhere",
      said: t(
        "The slide added for the chart is not in the deck, so anything drawn is on the slide you had selected. If the added slide is there, it is empty — delete it.",
      ),
    };
  const fate = await takeBackAddedSlide(ownSlideId);
  return { fate, said: ownSlideSentence(fate) };
}

/** A slide was asked for and PowerPoint named none: it may be in the deck, and nothing here can take it back. */
export const mayHaveAddedSentence = (): string =>
  t("An empty slide may have been added for the chart — delete it if it is in the deck.");

/** Put on `err` what became of the slide added for its chart: a named one is accounted for, an unnamed one is told by `unnamed`. */
export async function accountForAddedSlide(err: unknown, slideId?: string, unnamed?: string): Promise<void> {
  const said = slideId ? (await ownSlideAfterFailure(slideId)).said : unnamed;
  if (said) sayOwnSlide(err, said);
}

/** The Insert drew on the slide the user had selected because the slide added for the chart never showed up in the deck, or was deleted while the chart was drawn. */
export function wentToTheSelectedSlideSentence(): string {
  return t(
    "The slide added for the chart is not in the deck, so the chart went on the slide you had selected. If the added slide is there, it is empty — delete it.",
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

/** What a note says about the shapes of a chart: the fields of `UpdateLeft`, and whether its config was saved (`EditTarget.lost`). */
export type LeftOfAChart = Partial<UpdateLeft> & { lost?: EditTarget["lost"] };

/** How many of a chart's shapes sit loose on the slide as the user would count them, whether that is only a minimum, and whether it is every shape. */
export interface LooseCount {
  n: number;
  atLeast: boolean;
  whole: boolean;
}

/**
 * The loose shapes of one chart, counted as the user would count them on the slide. `looseShapes` is what the grouping left outside
 * the anchor; whether the anchor is itself loose depends on the target's `lost`. Unset (saved): the anchor is the chart, not counted.
 * `no-config`: one more loose shape. `unknown-shape`: it may be, so the count is a minimum. A grouped chart's anchor is its group.
 */
export function looseAsCounted(x: LeftOfAChart): LooseCount {
  const n = x.looseShapes ?? 0;
  if (!n || !x.looseUngrouped || !x.lost) return { n, atLeast: false, whole: false };
  return x.lost === "no-config" ? { n: n + 1, atLeast: false, whole: true } : { n, atLeast: true, whole: false };
}

/** "N shapes could not be grouped ...", worded for one and for several, and for a count that is a minimum. */
function looseSentence({ n, atLeast, whole }: LooseCount): string {
  // With nothing grouped and nothing saved there is no "rest" to go with.
  if (whole)
    return t("{n} shapes could not be grouped and sit loose on the slide — move or delete them together.", { n });
  if (atLeast)
    return n === 1
      ? t("At least 1 shape could not be grouped and sits loose on the slide — move or delete it along with the rest.")
      : t(
          "At least {n} shapes could not be grouped and sit loose on the slide — move or delete them along with the rest.",
          { n },
        );
  return n === 1
    ? t("1 shape could not be grouped and sits loose on the slide — move or delete it along with the rest.")
    : t("{n} shapes could not be grouped and sit loose on the slide — move or delete them along with the rest.", {
        n,
      });
}

/** The sentence about a chart's loose shapes, or none when there are none. */
export function looseSaid(x: LeftOfAChart): string[] {
  const loose = looseAsCounted(x);
  return loose.n ? [looseSentence(loose)] : [];
}

/**
 * What a run says about the shapes of the old chart it did not take off the slide: Update never deletes a shape nobody listed, so an
 * ungrouped chart with no saved list of parts loses only its anchor and the rest stays beside the new one.
 */
export function shapesLeftSentences(next: LeftOfAChart, ofSeveralCharts = false, ofAPicture = false): string[] {
  return shapesLeft(next, ofSeveralCharts, looseAsCounted(next), ofAPicture);
}

/** Whether the old chart is, or may be, still on the slide: a note that says so must not send the person to Undo for it. */
export const oldMayStay = (x: LeftOfAChart): boolean => !!(x.oldNotRemoved || x.oldUnconfirmed);

/** What a refused picture left: its rectangle on the slide (or no listing to say it did not), or only that the chart was drawn as shapes. */
function pictureSentences(next: Partial<UpdateLeft>, ofSeveralCharts: boolean): string[] {
  const said: string[] = [];
  // Of several charts these are several pictures on several slides: "the picture" and "the slide" would name one.
  if (next.pictureLeft)
    said.push(
      next.pictureLeft === 1
        ? t("PowerPoint refused the picture and left 1 shape of it on the slide — delete it by hand.")
        : ofSeveralCharts
          ? t("PowerPoint refused pictures and left {n} shapes of them on the slides — delete them by hand.", {
              n: next.pictureLeft,
            })
          : t("PowerPoint refused the picture and left {n} shapes of it on the slide — delete them by hand.", {
              n: next.pictureLeft,
            }),
    );
  if (next.pictureLeftUnknown && (ofSeveralCharts || !next.pictureLeft))
    said.push(
      ofSeveralCharts
        ? t(
            "PowerPoint refused pictures, and did not confirm their shapes were removed, so some may still be on the slides — check the slides.",
          )
        : t(
            "PowerPoint refused the picture, and did not confirm its shape was removed, so one may still be on the slide — check the slide.",
          ),
    );
  // Said unless the sentence about the refused rectangle already says the picture was refused.
  if (next.pictureRefused && !next.pictureLeft && !next.pictureLeftUnknown)
    said.push(
      ofSeveralCharts
        ? tn(
            next.pictureRefused,
            "PowerPoint refused the picture of 1 chart, so it was drawn as shapes instead.",
            "PowerPoint refused the pictures of {n} charts, so they were drawn as shapes instead.",
            { n: next.pictureRefused },
          )
        : t("PowerPoint refused the picture, so it was drawn as shapes instead."),
    );
  return said;
}

/** `shapesLeftSentences` with the loose count already worked out (a deck-wide run counts each chart's own, then adds them). */
function shapesLeft(
  next: Partial<UpdateLeft>,
  ofSeveralCharts: boolean,
  loose: LooseCount,
  ofAPicture = false,
): string[] {
  const said: string[] = [];
  // PowerPoint took the delete and the old chart is still there, under the new one. Nothing more is deleted. With `oldUnconfirmed` too
  // the count is a minimum, and nothing is said of the rest but that it is unconfirmed.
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
  // On ONE chart a count AND "could not be counted" is one fact (some are known to be there, and there may be more), said once. Over
  // several charts (`shapesLeftIn`) they are about different charts and each stands.
  const more = !!next.leftBehindUnknown && !next.oldUnconfirmed && !ofSeveralCharts;
  if (left && more)
    said.push(
      left === 1
        ? t(
            "At least 1 other old shape could not be identified and was left on the slide, and there may be more — check the slide.",
          )
        : t(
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
  if (next.partsUnlistedUnknown && (ofSeveralCharts || !next.partsUnlisted))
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
  // Of several charts, an "unknown" is about another chart than the count beside it, here and below: each is said.
  if (next.secondCopyUnknown && (ofSeveralCharts || !next.secondCopy))
    said.push(
      t(
        "PowerPoint did not say whether a second copy of the chart is on the slide. If there is one, delete it by hand.",
      ),
    );
  pushAll(said, pictureSentences(next, ofSeveralCharts));
  // Shapes the host answered with ids and then did not list: not called loose.
  if (next.missingShapes) said.push(missingSentence(next.missingShapes));
  // The new chart's group holds only the shapes PowerPoint named: the rest sit beside it, loose.
  if (loose.n) said.push(looseSentence(loose));
  return said;
}

/** New shapes the slide's own listing, agreeing with its shape count, does not hold: they may never have landed. */
function missingSentence(n: number): string {
  return n === 1
    ? t(
        "PowerPoint did not list 1 of the new shapes, so part of the drawing may be missing — check the slide, and if so press Undo (Ctrl+Z) and try again.",
      )
    : t(
        "PowerPoint did not list {n} of the new shapes, so part of the drawing may be missing — check the slide, and if so press Undo (Ctrl+Z) and try again.",
        { n },
      );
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
  const loose = {
    n: looseOf.reduce((sum, c) => sum + c.n, 0),
    atLeast: looseOf.some((c) => c.atLeast),
    whole: looseOf.every((c) => !c.n || c.whole),
  };
  // A chart with both a count and "could not be counted" says it once (see `shapesLeftSentences`), apart from the rest.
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
  // Summed field by field over EVERY field of `UpdateLeft`: a count adds up, a flag is true if any chart has it.
  const rest = shapesLeft(totalLeft(targets), targets.length > 1, loose);
  return [...merged, ...rest].join(" ");
}

/**
 * What the user can do when PowerPoint stopped answering: the host can lose changes it had already acknowledged, and a page that
 * crashed or hangs is mended by a refresh.
 */
export function hostStalledHelp(): string {
  return t(
    "PowerPoint stopped answering. If it shows an error or stays unresponsive, refresh the page, then check the slide.",
  );
}

/**
 * Add `hostStalledHelp` to an error that is PowerPoint not answering, unless the message already carries it
 * (an Insert said it) or the error is not a timeout.
 */
export function addStalledHelpOnce(err: unknown): void {
  if (!isTimeout(err)) return;
  const message = String((err as { message?: unknown }).message ?? "");
  if (message.includes(hostStalledHelp()) || message.includes(HOST_STALLED_HELP)) return;
  addToError(err, hostStalledHelp());
}

/** The fields of `UpdateLeft` an Insert says in its own words (and its own batch counters), so `insertRestOf` leaves them out. */
const INSERT_SAYS_ITSELF = new Set<keyof UpdateLeft>([
  "partsUnlisted",
  "partsUnlistedUnknown",
  "looseShapes",
  "looseUngrouped",
]);

/**
 * Every field of `UpdateLeft` that `x` carries and an Insert does not say itself. Read as the whole record, so a field added to the
 * interface reaches the Insert's note and the batch's without either being edited.
 */
export function insertRestOf(x: Partial<UpdateLeft> | undefined): Partial<UpdateLeft> {
  const rest: Record<string, unknown> = { ...updateLeftOf(x) };
  for (const k of INSERT_SAYS_ITSELF) delete rest[k];
  return rest as Partial<UpdateLeft>;
}

/** What became of the settings of a chart an Insert drew: from its target, or from what the renderer noted when it got no id. */
export const insertLost = (
  inserted: EditTarget | null,
  unnamed: "tagged" | "untagged" | "unknown",
): EditTarget["lost"] =>
  inserted?.lost ?? (unnamed === "untagged" ? "no-config" : unnamed === "unknown" ? "unknown-shape" : undefined);

/**
 * What an Insert says beyond its own result of the picture it was handed and the shapes it left: shapes drawn where a picture was
 * asked for (said unless the sentence about the refused rectangle already says the picture was refused), and the rest of `UpdateLeft`.
 */
export function insertLeftSentences(left: Partial<UpdateLeft> | undefined, pictureRefused: boolean): string[] {
  return shapesLeftSentences({ ...insertRestOf(left), ...(pictureRefused ? { pictureRefused: 1 } : {}) });
}

/** What the user is told when blank slides the add-in used while drawing could not be removed (`takeStrayScratchSlides`). */
export function strayScratchSentence(stray: { count: number; last: boolean }): string {
  if (stray.count > 1)
    return t("{n} blank slides the add-in used while drawing may still be in the deck; delete those that are.", {
      n: stray.count,
    });
  return stray.last
    ? t("A blank slide the add-in used while drawing could not be removed. It is the last slide; delete it by hand.")
    : t("A blank slide the add-in used while drawing may still be in the deck; delete it if it is.");
}
