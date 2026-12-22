/**
 * Is the shape under a remembered id still the chart's anchor?
 *
 * An edit target is a snapshot: a slide id and a shape id read when the chart was found. Before the update lands a
 * co-author can delete the chart, and PowerPoint can hand its id to a different shape (a logo pasted in, an undo). The
 * id alone then names a shape the user owns, and the redraw's delete would take it. `chart-tags.ts` already treats an
 * id reused by a part as real; the anchor is no different.
 *
 * WHAT PROVES IT IS OURS is the config tag (`POWERCHART_CONFIG`): every writer of a chart's anchor tags it, and a shape
 * that took over the id has not got it. A shape that took the id and DOES carry one (another real chart: a paste, a
 * Ctrl+D copy, an undo) is told apart by the DRAW NONCE: the anchor's `CHART_DRAW_TAG` is new for every anchor, the
 * target remembers it (`EditTarget.nonce`), and the shape must hold the same one. The nonce is read in the same
 * sync as the config tag. A Ctrl+D copy holds the original's nonce but another id, so an update of the original never
 * reaches it. Where the target has one, a shape that answers with no nonce, or another, is not the anchor it was read
 * from (a user shape that copied the config tag, another chart).
 *
 * A TARGET WITH NO NONCE (a chart drawn by an older build, a scan that refused an over-long value) is not proved by the
 * config tag alone: another real chart that took the id carries that too. Every chart this build draws holds a draw tag
 * (the settle pass that repairs a refused config write writes one with it, and the target it hands back names it), so a
 * nonce-less target is the anchor only of a shape that holds NO draw tag, asked by key in the same sync as the config
 * tag (nothing is transferred, no sync is added). A chart of an older build has none and is proved by presence, as before.
 * Residual: a chart whose nonce write the host refused while its config landed has none either, and so does a user shape
 * that copied the config tag onto a recycled id: both pass as an older build's chart.
 *
 * An anchor whose tag write was refused (`lost: "no-config"`) is not editable (nothing finds it, and the pane says so)
 * and the settle pass that repairs it does not delete by id, so refusing a redraw on it loses nothing.
 *
 * Two ways to the evidence:
 * - a shape the by-id lookup resolved carries the tag reads queued in the same sync (`wasConfig`, `wasDraw`, both VALUE
 *   reads): present means ours, and a tag the host ANSWERED as absent means it is not;
 * - a shape with no answered tag read (re-acquired from the slide's own collection after a refused sync, which carried
 *   no tag proxy that landed; or a host whose `.tags` would not queue one) has its config KEY (and the nonce, when the
 *   target has one) asked here, in one sync, only when there is such a shape.
 *
 * NEVER A READ ON A PLACEHOLDER. `old` has its `type` loaded by the resolve sync, so a placeholder that took a chart's id
 * is known to be one without asking it anything: it is not the chart, and a tag read addressed to it (the date
 * placeholder) rejects the whole sync on the web host (office-js#6237), which used to cost the legitimate charts beside
 * it in the same batch (Same Scale) their proof.
 *
 * THREE ANSWERS, NOT TWO. A shape the host answered for is `ours` or `not`; a shape it could not be asked about (the
 * read would not queue, or this sync failed) is `unconfirmed`: it is not touched, but it is not reported as gone either,
 * because nothing says it is. The caller hands that on (`UpdatedTargets.unconfirmed`) and the pane says it could not
 * confirm the chart and to try again, instead of "no longer on the slide — insert it again", which made a duplicate of a
 * chart that was still there. Nothing is thrown: the pane's recovery ladder rebuilds the slide on a throw. What the
 * resolve sync already answered stands when this sync fails.
 *
 * The read is as old as the sync that carried it, so an id taken over between that sync and the delete is not seen. That
 * window is a few round trips, not the whole time the pane held the target.
 */
import { boundedSync } from "./host-deadline";
import { CHART_DRAW_TAG, CHART_TAG, drawNonceOf, isPlaceholderShape } from "./chart-tags";
import { loadedValue } from "./office-proxy-read";
import { errorText } from "./office-error-text";
import { trace } from "../core/trace";

interface Anchor {
  old: PowerPoint.Shape;
  wasConfig: PowerPoint.Tag | undefined;
  wasDraw: PowerPoint.Tag | undefined;
  it: { target: { nonce?: string } };
}

/**
 * What ownAnchors found of one entry: `ours`, `not` (the host answered, and it is not the chart), `unconfirmed` (it could not
 * say), `no-settings` (the shape is there and the host answered that it holds no settings: a chart whose settings tag write was
 * refused, or another shape that took the id. Not the chart as far as the add-in can tell, and not proof the chart is gone).
 */
type Verdict = "ours" | "not" | "unconfirmed" | "no-settings";

/** The tag reads queued for an entry whose resolve sync did not answer them. */
interface Reads {
  config?: PowerPoint.Tag;
  draw?: PowerPoint.Tag;
}

/** Queue, for one entry, the reads its resolve sync did not answer (never for a placeholder: see `ownAnchors`). */
function queueReads(e: Anchor): Reads | undefined {
  const needConfig = loadedValue(() => e.wasConfig?.isNullObject) === undefined;
  const needDraw = e.it.target.nonce
    ? drawNonceOf(e.wasDraw) === undefined
    : loadedValue(() => e.wasDraw?.isNullObject) === undefined;
  if (!needConfig && !needDraw) return undefined;
  try {
    const reads: Reads = {};
    if (needConfig) {
      reads.config = e.old.tags.getItemOrNullObject(CHART_TAG);
      reads.config.load("key");
    }
    if (needDraw) {
      reads.draw = e.old.tags.getItemOrNullObject(CHART_DRAW_TAG);
      // The nonce where the target has one; only whether the tag is there where it has none (see `judge`).
      reads.draw.load(e.it.target.nonce ? "value" : "key");
    }
    return reads;
  } catch {
    // Nothing queued for it: the host would not take the read, and the entry is unconfirmed.
    return undefined;
  }
}

/**
 * The verdict for a target that remembers NO nonce, on the config tag having proved the shape a chart: it is the anchor only if
 * it holds no draw tag either. A chart this build drew always has one, so a shape that does is another chart that took the
 * id; one with none is what the target was read from (an older build's, or a repair whose nonce write was refused).
 */
function bareAnchorVerdict(draw: PowerPoint.Tag | undefined): Verdict {
  const absent = loadedValue(() => draw?.isNullObject);
  return absent === undefined ? "unconfirmed" : absent ? "ours" : "not";
}

/** The verdict on one entry, from the resolve sync's answers and the reads this file asked for. */
function judge(e: Anchor, reads: Reads | undefined): Verdict {
  // A placeholder carries none of our tags (everything we write goes onto a shape we drew) and a read addressed to one
  // rejects the whole sync on the web host (office-js#6237): it is not the chart, whatever else is asked.
  if (isPlaceholderShape(e.old)) return "not";
  const gone = loadedValue(() => (reads?.config ?? e.wasConfig)?.isNullObject);
  if (gone === undefined) return "unconfirmed";
  if (gone) return "no-settings";
  const want = e.it.target.nonce;
  if (!want) return bareAnchorVerdict(reads?.draw ?? e.wasDraw);
  const held = drawNonceOf(reads?.draw ?? e.wasDraw);
  if (held === undefined) return "unconfirmed";
  // The target read this nonce off the anchor, so a shape with none, or another, is not that anchor.
  return held === want ? "ours" : "not";
}

/**
 * Sort the entries into the ones whose shape proved to be the chart (`mine`), the ones the host could not be asked about
 * (`unconfirmed`: nothing was touched and the chart may well be there), the ones whose shape is there and holds no settings
 * (`noSettings`: nothing was touched; the add-in cannot find the chart by its settings, and a picture of it may still be on the
 * slide, so the pane says to check the slide, not that it is gone) and the rest, which are not there.
 */
export async function ownAnchors<E extends Anchor>(
  context: PowerPoint.RequestContext,
  entries: E[],
): Promise<{ mine: E[]; unconfirmed: E[]; noSettings: E[] }> {
  const asked = new Map<E, Reads>();
  for (const e of entries) {
    if (isPlaceholderShape(e.old)) continue;
    const reads = queueReads(e);
    if (reads) asked.set(e, reads);
  }
  if (asked.size) {
    try {
      await boundedSync(context, "confirming the charts are still charts");
    } catch (err) {
      trace("update", "the charts could not be confirmed — leaving them alone", { error: errorText(err) });
      // What the resolve sync already answered still stands; what this sync was to answer is unanswered.
      asked.clear();
    }
  }
  const verdicts = entries.map((e) => judge(e, asked.get(e)));
  const mine = entries.filter((_, i) => verdicts[i] === "ours");
  const unconfirmed = entries.filter((_, i) => verdicts[i] === "unconfirmed");
  const noSettings = entries.filter((_, i) => verdicts[i] === "no-settings");
  if (mine.length < entries.length) {
    trace("update", "a remembered shape id no longer names a chart — not touching it", {
      asked: entries.length,
      kept: mine.length,
      unconfirmed: unconfirmed.length,
      noSettings: noSettings.length,
    });
  }
  return { mine, unconfirmed, noSettings };
}
