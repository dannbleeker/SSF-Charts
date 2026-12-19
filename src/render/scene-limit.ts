/**
 * The most a scene may draw, and the one place that says so.
 *
 * The engine will BUILD up to ~3.1 million nodes (a 4096 x 256 line chart),
 * and a config tag read out of a deck we did not write can ask for that. No
 * slide holds it: `MAX_PART_IDS` (131,072) is the bound the parts list assumes
 * and thirteen times what a 100 x 100 heatmap already strains PowerPoint with.
 * A hostile 1024 x 64 tag drew 196,216 shapes. So a scene whose native shape
 * count passes the bound is refused BEFORE any host call: an insert draws
 * nothing and an update neither deletes nor draws, leaving the chart that is
 * there as it was.
 *
 * Every draw path ends in `insertSceneIntoSlide` or `updateChartsInSlides` (the
 * in-place update, Same Scale and the frame-origin repair go through the
 * second), and both call this first; `renderShapesChunked` calls it again as
 * the backstop for a caller that did not.
 */
import { estimateOfficeShapes, type Scene } from "../core/scene";
import { MAX_PART_IDS } from "./chart-tags";

/**
 * What the person reads. English here because this layer knows nothing of the
 * pane; the pane's catalogue holds the same text under this key (`errorLine`).
 */
export const SCENE_TOO_LARGE =
  "This chart is too large to draw: it would need more than 131,072 shapes, more than a slide can hold. Use fewer categories or series.";

/** Thrown for a scene past the bound; its message is `SCENE_TOO_LARGE`. */
export class SceneTooLargeError extends Error {
  constructor() {
    super(SCENE_TOO_LARGE);
    this.name = "SceneTooLargeError";
  }
}

/** Refuse a scene whose native shapes pass `MAX_PART_IDS`. Cheap: it counts nodes, never builds anything. */
export function assertDrawable(scene: Scene): void {
  // Nodes first: every node is at least one shape, so a count past the bound needs no walk.
  if (scene.nodes.length > MAX_PART_IDS || estimateOfficeShapes(scene) > MAX_PART_IDS) throw new SceneTooLargeError();
}
