/**
 * A picture chart is redrawn as a new picture, made in the pane before the slide is written. The size the person gave the
 * old one by hand has to be read first, or the new picture goes back to the stored size.
 */
import { trace } from "../core/trace";
import type { ChartConfig } from "../core/types";
import { anchorIsPicture, loadChartFromTarget, readChartShapes, type EditTarget } from "../render/powerpoint";
import { buildStoredScene } from "../render/scene-limit";

/** The host reads sizes back to about a tenth of a point. */
const SAME = 0.5;

/**
 * `cfg` at the size the picture of `target` has on the slide, or null to draw `cfg` as it is: the chart is not a picture,
 * it was not resized, the person has typed a size in the pane (theirs), or PowerPoint would not say.
 */
export async function atPictureSize(cfg: ChartConfig, target: EditTarget): Promise<ChartConfig | null> {
  try {
    const found = await loadChartFromTarget(target);
    if (!found) return null;
    const stored = buildStoredScene(JSON.parse(found.configJson) as ChartConfig);
    const asked = buildStoredScene(cfg);
    if (asked.width !== stored.width || asked.height !== stored.height) return null;
    if ((await anchorIsPicture(target.slideId, target.shapeId)) !== true) return null;
    const live = (await readChartShapes(target.slideId, target.shapeId))?.group;
    const { width, height } = live ?? {};
    if (!width || !height) return null;
    if (Math.abs(width - stored.width) < SAME && Math.abs(height - stored.height) < SAME) return null;
    trace("pane", "drawing the new picture at the size the user gave the old one", { width, height });
    return { ...cfg, width: Math.round(width * 10) / 10, height: Math.round(height * 10) / 10 };
  } catch {
    return null;
  }
}
