import type { Scene } from "../core/scene";
import type { ChartConfig } from "../core/types";
import { assertDrawable, buildStoredScene } from "../render/scene-limit";

/**
 * The one way the pane builds a scene from a config it was handed.
 *
 * The pane takes configs from pasted JSON, saved templates, "Edit selected chart", the batch box and
 * the sheet itself, and every one of them used to reach `buildChart` directly, so a 1024 x 64 line chart
 * (196,000 shapes) was built, serialised to SVG and parsed into the preview before anything said no.
 * `buildStoredScene` asks core's estimate first and builds only what may be drawn; `assertDrawable`
 * then counts the scene that exists. Either throws `SceneTooLargeError`, whose message the pane
 * translates (`errorLine`).
 */
export function buildPaneScene(config: ChartConfig): Scene {
  const scene = buildStoredScene(config);
  assertDrawable(scene);
  return scene;
}
