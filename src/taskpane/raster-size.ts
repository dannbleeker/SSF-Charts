import type { Scene } from "../core/scene";

/**
 * The size, in pixels, of the bitmap image mode and the PNG download draw a scene at.
 *
 * 2x the scene's point size (144 dpi), so the picture stays crisp on a zoomed slide, but never so
 * large that its longer side passes `MAX_RASTER_SIDE`: the engine lets a scene be 7199pt on a
 * side, and a flat 2x of that is a 14398 x 14398 canvas, 830 MB of RGBA from one config that
 * asked for a width of 1e9. Anything up to 2000pt on its longer side (every slide-sized chart)
 * keeps exactly 2x. The same rule as `rasterWidth` in `skill/scripts/pptx-paint.mjs`, which is
 * the skill's and cannot be imported here.
 */
export const MAX_RASTER_SIDE = 4000;

export function rasterSize(scene: Pick<Scene, "width" | "height">): { scale: number; width: number; height: number } {
  const longest = Math.max(scene.width, scene.height);
  const scale = longest * 2 > MAX_RASTER_SIDE ? MAX_RASTER_SIDE / longest : 2;
  return {
    scale,
    width: Math.max(1, Math.round(scene.width * scale)),
    height: Math.max(1, Math.round(scene.height * scale)),
  };
}
