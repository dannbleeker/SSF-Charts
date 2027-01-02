/**
 * The size a chart stands at on the slide, for the paths that draw it from its config without writing onto its shapes: a
 * picture is rasterised in the pane, and a rebuilt slide or a fallback picture is made from the scene alone. Without it,
 * the size the person gave the chart by hand goes back to the stored one.
 */
import type { Scene } from "../core/scene";
import { groupScaleOfScene, liveScaleOfScene } from "../core/scene-diff";
import { trace } from "../core/trace";
import type { ChartConfig } from "../core/types";
import { readChartShapes } from "./chart-shapes";
import { keptSize } from "./in-place";
import { pictureSizeOf } from "./parts-list-kept";
import { buildStoredScene } from "./scene-limit";
import { loadChartFromTarget } from "./selection-read";
import type { EditTarget } from "./render-types";

/** The host reads sizes back to about a tenth of a point. */
const SAME = 0.5;

/** The live size of a chart drawn as shapes: the stored scene's, stretched by what the person stretched its group by. */
async function groupSize(stored: Scene, target: EditTarget): Promise<{ width: number; height: number } | null> {
  // A shape the last answer says is no group: the host refuses the whole read of one asked for its group.
  if (target.anchorIsNoGroup) return null;
  const seen = await readChartShapes(target.slideId, target.shapeId);
  if (!seen?.isGroup) return null;
  const scale = liveScaleOfScene(stored, seen.members ?? []) ?? groupScaleOfScene(stored, seen.group);
  return scale && { width: stored.width * scale.x, height: stored.height * scale.y };
}

/**
 * `cfg` at the size the chart of `target` has on the slide, or null to draw `cfg` as it is: it was not resized, the person
 * has typed a size in the pane (theirs), the size is under the smallest a chart is drawn at, or PowerPoint would not say.
 */
export async function atSlideSize(cfg: ChartConfig, target: EditTarget): Promise<ChartConfig | null> {
  try {
    const found = await loadChartFromTarget(target);
    if (!found) return null;
    const stored = buildStoredScene(JSON.parse(found.configJson) as ChartConfig);
    const asked = buildStoredScene(cfg);
    if (asked.width !== stored.width || asked.height !== stored.height) return null;
    const live = (await pictureSizeOf(target.slideId, target.shapeId)) ?? (await groupSize(stored, target));
    const size = live && keptSize(live.width, live.height);
    if (!size) return null;
    if (Math.abs(size.width - stored.width) < SAME && Math.abs(size.height - stored.height) < SAME) return null;
    trace("pane", "drawing the chart at the size the user gave it", size);
    return { ...cfg, ...size };
  } catch {
    return null;
  }
}
