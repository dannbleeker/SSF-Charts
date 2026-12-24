/**
 * How many of a chart's own shapes are still on its slide after the chart itself could not be found.
 *
 * A person who ungroups a chart in PowerPoint removes the group, and the group is where the settings live (`POWERCHART_CONFIG`), so an
 * Update finds nothing by the remembered id. The shapes the group held stay where they were, and "insert it again" then draws a second
 * chart beside them. This is asked only after an update answered "gone", in a context of its own, and never throws: a read the host
 * does not answer is 0, which leaves the plain sentence.
 *
 * WHAT COUNTS. A shape is the chart's own when it holds its owner (`<anchorId>:<nonce>`, `CHART_OWNER_TAG`: the parts of a chart that was
 * never grouped, or grouped late), or when it carries a name only the engine gives (`drawnByEngine`), lies where the chart was drawn, and
 * holds no other chart's owner. The members of a group never held an owner tag, so for the usual ungrouped chart the name and the place
 * are all there is. A shape that holds a chart's settings is a chart and never a piece: the note says to delete the pieces. Two shapes are the least that is claimed, because one engine-named shape could be anything.
 */
import { trace } from "../core/trace";
import { ppRun } from "./host-run";
import { boundedSync } from "./host-deadline";
import { loadedValue } from "./office-proxy-read";
import { errorText } from "./office-error-text";
import { CHART_OWNER_TAG, CHART_TAG, isPlaceholderShape } from "./chart-tags";
import { drawnByEngine } from "./part-evidence";
import { ownerValue } from "./owner-tags";

/** What an edit target says of the chart, and the size it was drawn at. */
export interface ChartFrame {
  slideId: string;
  shapeId: string;
  left: number;
  top: number;
  nonce?: string;
  partIds?: string[];
  width: number;
  height: number;
}

/** The fewest shapes said to be a chart's pieces. */
const LEAST_PIECES = 2;
/** The most shapes whose owner is read: a chart past this is counted from those. */
const MOST_ASKED = 2000;
/** A shape of the chart starts no further left or above the frame than this (points): the group's box began at its first member. */
const SLACK = 2;
/** A member starts inside the frame; a chart resized afterwards stretches it, so the far side is generous. */
const REACH = 1.5;

const number = (read: () => unknown): number | undefined => {
  const v = loadedValue(read);
  return typeof v === "number" && Number.isFinite(v) ? v : undefined;
};

export async function chartPiecesLeft(chart: ChartFrame): Promise<number> {
  try {
    return await ppRun(async (context) => {
      const slide = context.presentation.slides.getItemOrNullObject(chart.slideId);
      slide.load("id");
      slide.shapes.load("items/id,items/name,items/type,items/left,items/top");
      await boundedSync(context, "looking for the pieces of a chart that is gone");
      const items = loadedValue(() => slide.shapes.items);
      if (loadedValue(() => slide.isNullObject) !== false || !Array.isArray(items)) return 0;
      const listed = new Set(chart.partIds ?? []);
      const asked = items
        .filter((s) => {
          const id = loadedValue(() => s.id);
          if (id === undefined || id === chart.shapeId) return false;
          if (listed.has(id)) return true;
          if (!drawnByEngine(s) || isPlaceholderShape(s)) return false;
          const left = number(() => s.left);
          const top = number(() => s.top);
          return (
            left !== undefined &&
            top !== undefined &&
            left >= chart.left - SLACK &&
            left <= chart.left + chart.width * REACH &&
            top >= chart.top - SLACK &&
            top <= chart.top + chart.height * REACH
          );
        })
        .slice(0, MOST_ASKED);
      if (asked.length < LEAST_PIECES) return 0;
      const owners = asked.map((s) => {
        const tag = s.tags.getItemOrNullObject(CHART_OWNER_TAG);
        tag.load("value");
        const settings = s.tags.getItemOrNullObject(CHART_TAG);
        settings.load("key");
        return { id: loadedValue(() => s.id) as string, tag, settings };
      });
      await boundedSync(context, "reading whose pieces they are");
      const ours = chart.nonce ? ownerValue(chart.shapeId, chart.nonce) : undefined;
      let n = 0;
      for (const { id, tag, settings } of owners) {
        if (loadedValue(() => settings.isNullObject) !== true) continue;
        const gone = loadedValue(() => tag.isNullObject);
        if (gone === undefined) continue;
        const owner = gone ? undefined : loadedValue(() => tag.value);
        // Another chart's part is not ours; a part that names this chart is, wherever it lies; a shape that names nobody is the
        // chart's by its name and place alone, which a parts list (anyone can write one) does not add to.
        if (owner === undefined ? !listed.has(id) : owner === ours) n++;
      }
      return n >= LEAST_PIECES ? n : 0;
    });
  } catch (err) {
    trace("update", "looking for the pieces of a chart that is gone failed", { error: errorText(err) });
    return 0;
  }
}
