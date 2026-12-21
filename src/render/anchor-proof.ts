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
 * reaches it. Where either side has no nonce (a chart drawn by an older build, a nonce write the host refused) the
 * config tag's presence is all the proof there is, as before; an answered, different nonce is another chart. An anchor whose tag write was refused (`lost: "no-config"`) is not editable
 * (nothing finds it, and the pane says so) and the settle pass that repairs it does not delete by id, so refusing a
 * redraw on it loses nothing.
 *
 * Two ways to the evidence:
 * - a shape the by-id lookup resolved carries the tag read queued in the same sync (`wasConfig`): present means ours,
 *   and a tag the host ANSWERED as absent means it is not;
 * - a shape with no answered tag read (re-acquired from the slide's own collection after a refused sync, which carried
 *   no tag proxy that landed; or a host whose `.tags` would not queue one) has its key asked here, in one sync, only
 *   when there is such a shape. A read that fails proves nothing and leaves the shape alone.
 *
 * The read is as old as the sync that carried it, so an id taken over between that sync and the delete is not seen. That
 * window is a few round trips, not the whole time the pane held the target.
 */
import { boundedSync } from "./host-deadline";
import { CHART_DRAW_TAG, CHART_TAG, drawNonceOf } from "./chart-tags";
import { loadedValue } from "./office-proxy-read";
import { errorText } from "./office-error-text";
import { trace } from "../core/trace";

interface Anchor {
  old: PowerPoint.Shape;
  wasConfig: PowerPoint.Tag | undefined;
  wasDraw: PowerPoint.Tag | undefined;
  it: { target: { nonce?: string } };
}

/** The nonce the entry's shape holds against the one its target remembers: false only for another one, answered. */
function sameChartNonce(e: Anchor, asked: PowerPoint.Tag | undefined): boolean {
  const want = e.it.target.nonce;
  if (!want) return true;
  const held = drawNonceOf(asked ?? e.wasDraw);
  // An unread nonce proves nothing for or against a shape whose config the host did answer for: the older rule stands.
  return held === undefined || held === null || held === want;
}

/** The entries whose shape proved to carry a chart's config tag; the rest are returned as not there. */
export async function ownAnchors<E extends Anchor>(context: PowerPoint.RequestContext, entries: E[]): Promise<E[]> {
  const asked = new Map<E, PowerPoint.Tag>();
  const askedDraw = new Map<E, PowerPoint.Tag>();
  for (const e of entries) {
    const needConfig = loadedValue(() => e.wasConfig?.isNullObject) === undefined;
    const needDraw = !!e.it.target.nonce && drawNonceOf(e.wasDraw) === undefined;
    if (!needConfig && !needDraw) continue;
    try {
      if (needConfig) {
        const tag = e.old.tags.getItemOrNullObject(CHART_TAG);
        tag.load("key");
        asked.set(e, tag);
      }
      if (needDraw) {
        const draw = e.old.tags.getItemOrNullObject(CHART_DRAW_TAG);
        draw.load("value");
        askedDraw.set(e, draw);
      }
    } catch {
      // Nothing queued for it: it is not proven, and stays out.
    }
  }
  if (asked.size || askedDraw.size) {
    try {
      await boundedSync(context, "confirming the charts are still charts");
    } catch (err) {
      trace("update", "the charts could not be confirmed — leaving them alone", { error: errorText(err) });
      asked.clear();
      askedDraw.clear();
    }
  }
  const mine = entries.filter(
    (e) =>
      loadedValue(() => (asked.get(e) ?? e.wasConfig)?.isNullObject) === false && sameChartNonce(e, askedDraw.get(e)),
  );
  if (mine.length < entries.length) {
    trace("update", "a remembered shape id no longer names a chart — not touching it", {
      asked: entries.length,
      kept: mine.length,
    });
  }
  return mine;
}
