/**
 * DID EACH AGENDA SLIDE KEEP WHAT WAS DRAWN ON IT? One count read for all of them, asked after the draws.
 *
 * An agenda slide is drawn ungrouped and untagged, so nothing else would notice a batch the host answered and never landed
 * (`faults.loseDrawBatches`, seen on PowerPoint for the web): slides of 0, 6, 9 and 9 shapes under a pane that said "Done.".
 *
 * POSITIVE EVIDENCE ONLY, as in `new-chart-proof.ts`: a count that is short says "incomplete" only when every answered read on the
 * draw's own schedule (`settleTiming.pauses`) said short, because the web host lists a new slide as empty for a moment. A count
 * that was refused or never answered says nothing, and a later read that did not answer does not take back an earlier one.
 */
import { trace } from "../core/trace";
import { countSlideShapesOnce } from "./deck-slides";
import { pauseMs, settleTiming } from "./draw-first";
import { untilStopped } from "./run-stop";

/** The positions (0-based) of the slides that hold fewer shapes than were drawn on them, as far as the host would say. */
export async function incompleteAgendaSlides(
  ids: string[],
  drawn: number[],
  /** What each slide held before the draw (its own date, footer and number placeholders): not part of what was drawn, so added to what is expected. */
  held?: Map<string, number>,
): Promise<number[]> {
  const verdict = new Map<number, "short" | "whole">();
  let todo = ids.map((_, i) => i).filter((i) => drawn[i] > 0);
  for (const [n, ms] of settleTiming.pauses.entries()) {
    if (!todo.length) break;
    // A Stop ends the wait before the schedule did, and a verdict not yet believed is not given.
    if (
      ms &&
      (await untilStopped(
        pauseMs(ms).then(() => false),
        true,
      ))
    )
      return [];
    const counts = await countSlideShapesOnce(todo.map((i) => ids[i]));
    for (const i of todo) {
      const seen = counts.get(ids[i]);
      if (seen !== undefined) verdict.set(i, seen < drawn[i] + (held?.get(ids[i]) ?? 0) ? "short" : "whole");
    }
    todo = todo.filter((i) => verdict.get(i) === "short");
    if (todo.length)
      trace("insert", "an agenda slide holds fewer shapes than were drawn on it", { read: n + 1, slides: todo.length });
  }
  return todo;
}
