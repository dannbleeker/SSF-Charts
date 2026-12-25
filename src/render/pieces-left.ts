/**
 * Whether a slide still holds loose shapes of a chart that itself could not be found.
 *
 * A person who ungroups a chart in PowerPoint removes the group, and the group is where the settings live (`POWERCHART_CONFIG`), so an
 * Update finds nothing by the remembered id. The shapes the group held stay where they were, and "insert it again" then draws a second
 * chart beside them. This is asked only after an update answered "gone", in a context of its own, and never throws: a read the host
 * does not answer is false, which leaves the plain sentence.
 *
 * WHAT COUNTS. A shape with a name only the engine gives (`drawnByEngine`), no settings of its own (that is a whole chart) and no other
 * chart's owner, that no other chart's parts list names and that is not part of an agenda slide. The members of a group never held an owner tag, so nothing proves WHICH chart they were: not their place, for the
 * chart may have been moved or resized since the pane last read it. The note therefore says "if you ungrouped it", and gives no number.
 */
import { trace } from "../core/trace";
import { ppRun } from "./host-run";
import { boundedSync } from "./host-deadline";
import { loadedValue } from "./office-proxy-read";
import { errorText } from "./office-error-text";
import { CHART_OWNER_TAG, CHART_PARTS_TAG, CHART_TAG, partIdsOf, readChartTagValues } from "./chart-tags";
import { drawnByEngine } from "./part-evidence";
import { ownerValue } from "./owner-tags";

/** The fewest shapes said to be a chart's: one engine-named shape could be anything. */
const LEAST_PIECES = 2;
/** The agenda slides this add-in builds hold untagged shapes the engine-name test accepts; they are never a chart's. */
const AGENDA_NAME = /^agenda-(?:title|rule|(?:item|num|hl)-\d+)$/;
/** The most shapes whose tags are read. */
const MOST_ASKED = 2000;
/** The most anchors whose parts lists are read. */
const MOST_ANCHORS = 24;
/** The tag text one look may receive (an owner is ~40 characters, a list of 2,000 ids ~32 KiB); past it the answer is false. */
const OWNER_BUDGET = 256 * 1024;
const OWNER_SMALL = 256;
const LIST_BUDGET = 1024 * 1024;
const LIST_SMALL = 64 * 1024;
const LIST_BATCH_MAX = 4;

export async function chartPiecesLeft(chart: { slideId: string; shapeId: string; nonce?: string }): Promise<boolean> {
  try {
    return await ppRun(async (context) => {
      const slide = context.presentation.slides.getItemOrNullObject(chart.slideId);
      slide.load("id");
      slide.shapes.load("items/id,items/name,items/type");
      await boundedSync(context, "looking for the pieces of a chart that is gone");
      const items = loadedValue(() => slide.shapes.items);
      if (loadedValue(() => slide.isNullObject) !== false || !Array.isArray(items)) return false;
      // KEYS FIRST: which shapes hold settings; the text of a tag (up to 32 MiB a value, moved whole) is asked only under a budget.
      const rows = items.slice(0, MOST_ASKED).map((shape) => {
        const settings = shape.tags.getItemOrNullObject(CHART_TAG);
        settings.load("key");
        const engine = drawnByEngine(shape) && !AGENDA_NAME.test(loadedValue(() => shape.name) ?? "");
        return { shape, settings, engine };
      });
      await boundedSync(context, "looking for which shapes hold chart settings");
      const absent = (tag: PowerPoint.Tag) => loadedValue(() => tag.isNullObject);
      const bare = rows.filter((r) => r.engine && absent(r.settings) === true).map((r) => r.shape);
      const anchors = rows.filter((r) => absent(r.settings) === false).map((r) => r.shape);
      // A slide does not hold dozens of old ungrouped charts: past this the plain sentence stands.
      if (bare.length < LEAST_PIECES || anchors.length > MOST_ANCHORS) return false;
      const sync = (what: string) => () => boundedSync(context, what);
      const ours = chart.nonce ? ownerValue(chart.shapeId, chart.nonce) : undefined;
      const maybe: PowerPoint.Shape[] = [];
      const notRead = await readChartTagValues<{ owner: PowerPoint.Tag }>(
        bare,
        sync("reading whose pieces they are"),
        (i, { owner }) => {
          if (absent(owner) === true || (ours !== undefined && loadedValue(() => owner.value) === ours))
            maybe.push(bare[i]);
          return true;
        },
        undefined,
        (shape) => {
          const owner = shape.tags.getItemOrNullObject(CHART_OWNER_TAG);
          owner.load("value");
          return { owner };
        },
        { left: OWNER_BUDGET, small: OWNER_SMALL },
      );
      if (notRead || maybe.length < LEAST_PIECES) return false;
      // Any chart's parts list names its own shapes (the lists of the anchors only: they may be large).
      const listed = new Set<string>();
      const unread = await readChartTagValues<{ parts: PowerPoint.Tag }>(
        anchors,
        sync("reading which shapes other charts list"),
        (_, { parts }) => {
          for (const id of partIdsOf(parts) ?? []) listed.add(id);
          return true;
        },
        undefined,
        (shape) => {
          const parts = shape.tags.getItemOrNullObject(CHART_PARTS_TAG);
          parts.load("value");
          return { parts };
        },
        { left: LIST_BUDGET, max: LIST_BATCH_MAX, small: LIST_SMALL },
      );
      if (unread) return false;
      return maybe.filter((shape) => !listed.has(loadedValue(() => shape.id) ?? "")).length >= LEAST_PIECES;
    });
  } catch (err) {
    trace("update", "looking for the pieces of a chart that is gone failed", { error: errorText(err) });
    return false;
  }
}
