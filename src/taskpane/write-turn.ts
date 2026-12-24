import { agendaSlidesOf, mayNotMatchOf, untouchedOf, wreckageOf } from "../render/powerpoint";
import { chartGoneSentences, mayNotMatchSentences, ownSlideOf, remainsOf, untouchedSentences } from "./failed-draw";
import { t, tn } from "./i18n";

/**
 * The write queue: one write to a chart on the slide at a time, and the words for
 * a write that was stopped.
 *
 * Module state (`writesPending`, `writeTail`) is a single instance by design —
 * the whole pane queues behind one tail, so this file must never be duplicated
 * or its counters re-created per caller.
 */

/**
 * Writes that rewrite a chart on the slide — Update, Insert, Same Scale,
 * Explode — running now or waiting for their turn. See `inWriteTurn`.
 *
 * `guard()` disables the buttons a CLICK comes from, but the auto-update timer
 * calls `doInsert` directly and never sees that. See `maybeAutoUpdate`.
 */
let writesPending = 0;

/** The write at the back of the queue; the next one starts when it settles. */
let writeTail: Promise<void> = Promise.resolve();

export const writeInFlight = (): boolean => writesPending > 0;

/**
 * Run `write` once every write started before it has settled — NEVER TWO WRITES
 * TO ONE CHART AT ONCE, enforced where the writes start rather than by whoever
 * remembers to ask.
 *
 * The rule used to be a boolean, set by `doInsert` alone and read by the
 * auto-update timer alone, so it held in one direction only: the timer waited
 * for a clicked Update, and nothing waited for anything else. Same Scale and
 * Explode never set it; a click on Update never read it; and the timer is not a
 * guarded action, so the Insert button stays live while an auto-update writes.
 * Measured against the real renderer on the fake host, two updates to one target
 * started together both succeed and leave TWO tagged copies of the chart on the
 * slide (18 shapes where one chart has 9), and one started a few microtasks
 * after the other resolves the shape id the first has just replaced, gets
 * nothing back, and makes the pane say "That chart is no longer on the slide"
 * about a chart that was written fine.
 *
 * A QUEUE, NOT A REFUSAL. A click on Update during an auto-update is an edit the
 * user wants on the slide; dropping it loses it and refusing it makes the button
 * look broken. The write that waited reads the pane — config AND edit target —
 * only when its turn comes, so it writes to the target the write before it
 * returned and not to the one that write had just replaced.
 *
 * A counter rather than a flag, for the same reason `hostWork` is one: a flag
 * cleared by whichever write finishes first declares the slide idle while a
 * second is still waiting on it.
 */
export async function inWriteTurn<T>(write: () => Promise<T>): Promise<T> {
  const queued = writesPending > 0;
  writesPending++;
  const turn = writeTail;
  let pass!: () => void;
  writeTail = new Promise<void>((resolve) => (pass = resolve));
  try {
    // Not awaited when nothing is ahead: an uncontended write starts in the same
    // tick it always did, so only a write that actually has to wait pays for it.
    if (queued) await turn;
    return await write();
  } finally {
    writesPending--;
    pass();
  }
}
/**
 * What the pane says once a Stop has taken effect. Two different things are true
 * behind the one button.
 *
 * A stop that lands BEFORE a chart's old shapes are deleted leaves the chart
 * exactly as it was, and "anything already drawn was kept" is right. A stop that
 * lands AFTER leaves nothing: an update deletes the old chart and commits that
 * before it draws the first new shape, and the sweep that keeps Stop from
 * leaving debris under a half-drawn chart removes the half-drawn chart as well.
 * That is documented behaviour (the manual, "Stopping a long operation": a chart
 * caught mid-redraw is cleared and Ctrl+Z restores the original) and it is not
 * what "kept" says. Measured against the real renderer on the fake host: a Stop
 * after the first batch, and one during the delete's own sync, both ended with
 * no shapes and no group on the slide, the note saying "kept" and the button
 * still reading "Update chart".
 *
 * The error says which. `wreck()` in the renderer attaches the wreckage only
 * once the delete has committed, so its presence is the proof the delete was SENT, not that the host took it: a host that
 * ignores `delete()` leaves the old chart, and `oldNotRemoved` / `oldNoneRemoved` (read off the slide's listing behind
 * the delete) make `chartGoneSentence` say so instead of "removed". Its `leftBehind` says how many of the
 * old chart's other shapes the delete did not take (`shapesLeftSentences`): "removed" is then only its anchor. The sweep
 * of the half-drawn new chart may not clear it either (`remainsOf`): those sentences end the note, so a Stop never says
 * "removed" over a slide that still holds the debris. Same Scale and Explode reach this through the same error.
 */
export function stopNote(err?: unknown): string {
  // What became of a slide added for the chart ends every Stop note: it is on the deck whatever the chart's own fate was.
  return [stopNoteOfChart(err), ...(err !== undefined ? ownSlideOf(err) : [])].join(" ");
}

/** What a Stop says of an agenda insert's slides: it took back the ones it had added, which "anything drawn was kept" would deny. */
function stopNoteOfAgenda(err: unknown): string | undefined {
  const a = agendaSlidesOf(err);
  if (!a || (!a.added && !a.unattributed)) return undefined;
  const removed = a.added - a.stuck;
  const lead = a.stuck
    ? tn(
        a.stuck,
        "Stopped — an agenda slide it had added could not be removed and may still be in the deck.",
        "Stopped — {n} agenda slides it had added could not be removed and may still be in the deck.",
        { n: a.stuck },
      )
    : removed
      ? tn(
          removed,
          "Stopped — the agenda slide it had added was removed.",
          "Stopped — the {n} agenda slides it had added were removed.",
          { n: removed },
        )
      : t("Stopped.");
  const apart = a.unattributed
    ? tn(
        a.unattributed,
        "An agenda slide it may have added could not be told apart from yours and was left in the deck.",
        "Up to {n} agenda slides it may have added could not be told apart from yours and were left in the deck.",
        { n: a.unattributed },
      )
    : "";
  return [lead, apart].filter(Boolean).join(" ");
}

function stopNoteOfChart(err?: unknown): string {
  const agenda = err !== undefined ? stopNoteOfAgenda(err) : undefined;
  if (agenda) return agenda;
  const w = err !== undefined ? wreckageOf(err) : undefined;
  if (err !== undefined && mayNotMatchOf(err)) return mayNotMatchSentences(err, true).join(" ");
  if (err !== undefined && untouchedOf(err)) return untouchedSentences(err, true).join(" ");
  if (!w) return t("Stopped — anything already drawn was kept.");
  // An ungrouped chart with no list of parts lost only its anchor, and a grouped one's loose shapes were never in the
  // group: the rest of the old chart is still on the slide, and "removed" alone would say otherwise.
  return [
    ...chartGoneSentences(w, true),
    // What the sweep of the half-drawn chart could not clear or name: the Stop path prints this note, not the error's
    // message the sweep wrote it into.
    ...remainsOf(err),
  ].join(" ");
}
