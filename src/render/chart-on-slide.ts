/**
 * Which chart is on a slide NOW, read fresh: the old one, a whole new one, or neither.
 *
 * Asked after a redraw failed, before anything decides what the failure cost. Real PowerPoint for the web, 2026-12-23 (trace s1): the
 * new chart's shapes never landed, the old chart was still whole, and the pane still REPLACED the slide ("speaker notes, transition or
 * animation on it are gone") because its gate looked only at what the slide held, not at which chart it was. The read is the deck scan,
 * in a context of its own (never the one that failed), and a chart is identified the way every proof in this renderer is: by shape id AND
 * draw nonce, never by id alone, since a freed id can belong to another chart now. A chart is the new one only where
 * its nonce was made since the write began (`drawMark`): a chart with the same settings that was there before is not.
 *
 * What it says is what was SEEN, never what was not: `oldThere` (the chart the update began with, by id and nonce), `fresh` (a chart that is
 * drawn by this write, holds the config the update wrote, and whose group holds every shape it drew), `partial` (the same, short of shapes),
 * and `complete` (the whole deck was read, so that the absence of a chart is a finding and not a gap in the read).
 */
import { listChartsInDeck, scanIsComplete } from "./deck-scan";
import { readChartShapes } from "./chart-shapes";
import { drawnSince } from "./owner-tags";
import type { EditTarget } from "./render-types";

/** Whether a stored config is the one an update wrote: the same text, or the same chart once both are parsed. */
export function sameConfigText(stored: string, wrote: string): boolean {
  if (stored === wrote) return true;
  try {
    return JSON.stringify(JSON.parse(stored)) === JSON.stringify(JSON.parse(wrote));
  } catch {
    return false;
  }
}

/**
 * How many shapes a chart holds on the slide, read live from its group's members; undefined for anything else (a loose chart's parts
 * list is a tag that says what was drawn, not what is there) and when the host would not say.
 */
export async function shapesOfGroupedChart(target: EditTarget): Promise<number | undefined> {
  if (target.anchorIsNoGroup) return undefined;
  const reading = await readChartShapes(target.slideId, target.shapeId);
  return reading?.isGroup === true && reading.members ? reading.members.length : undefined;
}

export interface ChartsOnSlide {
  /** The chart the update began with is on the slide (id and draw nonce). */
  oldThere: boolean;
  /** A whole new chart: not the old one, the config that was written, every shape of the draw in its group. */
  fresh?: EditTarget;
  /** A chart that holds the written config but not every shape: its target and how many shapes it holds. */
  partial?: { target: EditTarget; landed: number };
  /** The deck scan was complete: an absence is a finding. False also when the read failed. */
  complete: boolean;
}

export async function chartsOnSlide(
  old: EditTarget,
  wrote: string | undefined,
  drew: number,
  since: number,
): Promise<ChartsOnSlide> {
  let scan;
  try {
    scan = await listChartsInDeck();
  } catch {
    return { oldThere: false, complete: false };
  }
  const complete = scanIsComplete(scan);
  const here = scan.charts.filter((c) => c.target.slideId === old.slideId);
  const isOld = (c: { target: EditTarget }) => c.target.shapeId === old.shapeId && c.target.nonce === old.nonce;
  const oldThere = here.some(isOld);
  let partial: ChartsOnSlide["partial"];
  if (wrote) {
    for (const c of here
      .filter((x) => !isOld(x) && drawnSince(since, x.target.nonce) && sameConfigText(x.configJson, wrote))
      .reverse()) {
      const landed = await shapesOfGroupedChart(c.target);
      if (landed === undefined) continue;
      if (landed >= drew) return { oldThere, fresh: c.target, complete };
      partial ??= { target: c.target, landed };
    }
  }
  return { oldThere, ...(partial ? { partial } : {}), complete };
}
