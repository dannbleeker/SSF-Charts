/**
 * The size a chart stands at on the slide, for the paths that draw it from its config without writing onto its shapes: a
 * picture is rasterised in the pane, and a rebuilt slide or a fallback picture is made from the scene alone. Without it,
 * the size the person gave the chart by hand goes back to the stored one.
 */
import { trace } from "../core/trace";
import type { ChartConfig } from "../core/types";
import { boundedSync } from "./host-deadline";
import { forgetGroupReadRefusal, ppRun } from "./host-run";
import { measureResize, resizedSize } from "./in-place";
import { anchorIsPicture } from "./parts-list-kept";
import type { EditTarget } from "./render-types";
import { untilStopped } from "./run-stop";
import { buildStoredScene } from "./scene-limit";
import type { SeenOnTheSlide } from "./shape-evidence";
import { resolveChartsToUpdate } from "./update-resolve";

/** The chart's config at the size it has on the slide, and that size, for the pane and the target the write hands back. */
export interface OnSlideSize {
  cfg: ChartConfig;
  /** The size the chart stands at, where it is not the one `cfg` was asked at. */
  size?: { width: number; height: number };
  /** How far the chart's corner stands from where its frame's would put it: a title deleted by hand no longer holds it open. */
  cornerLost?: { x: number; y: number };
}

/** What the shapes of `target` say of a hand resize, read the way an update reads them. */
async function seenOnTheSlide(cfg: ChartConfig, target: EditTarget): Promise<SeenOnTheSlide> {
  // A picture is never asked for its group: the host refuses the whole read of a shape that is none.
  const ofPicture = (await anchorIsPicture(target.slideId, target.shapeId)) === true;
  // A refusal in an earlier batch says nothing about this one.
  forgetGroupReadRefusal();
  return ppRun(async (context) => {
    const seen: SeenOnTheSlide = {};
    const it = {
      scene: buildStoredScene(cfg),
      target,
      opts: { tagData: JSON.stringify(cfg), ...(ofPicture && { ofPicture }) },
    };
    const [entry] = await resolveChartsToUpdate(context, [it], new Set(), new Set());
    if (!entry) return seen;
    await boundedSync(context, "reading the size of a chart on its slide");
    measureResize(entry, seen);
    return seen;
  });
}

/**
 * `cfg` at the size the chart of `target` has on the slide, and what of its corner was deleted by hand; null where there is
 * neither, or PowerPoint would not say. The size is left as asked where the chart was not resized, the person has typed one
 * in the pane (theirs), or it is under the smallest a chart is drawn at.
 */
export function atSlideSize(cfg: ChartConfig, target: EditTarget): Promise<OnSlideSize | null> {
  // A Stop ends the wait for every caller, also on a read the host does not answer; what they draw next takes none of it.
  return untilStopped(readAtSlideSize(cfg, target), null);
}

async function readAtSlideSize(cfg: ChartConfig, target: EditTarget): Promise<OnSlideSize | null> {
  try {
    const { prev, scale, cornerLost } = await seenOnTheSlide(cfg, target);
    const asWritten = cornerLost ? { cfg, cornerLost } : null;
    if (!prev || !scale) return asWritten;
    const asked = buildStoredScene(cfg);
    if (asked.width !== prev.width || asked.height !== prev.height) return asWritten;
    const size = resizedSize(prev, scale);
    if (!size || (size.width === prev.width && size.height === prev.height)) return asWritten;
    trace("pane", "drawing the chart at the size the user gave it", size);
    return { cfg: { ...cfg, ...size }, size, cornerLost };
  } catch {
    return null;
  }
}
