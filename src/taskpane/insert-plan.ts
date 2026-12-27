import { clampDim, DEFAULT_SIZE } from "../core/chart";
import { placeChart, type Rect } from "../core/placement";
import { estimateOfficeShapes, type Scene } from "../core/scene";
import type { ChartConfig } from "../core/types";
import { dropShapeSelection, readInsertSelection, readSelectedSlideId, slideSize } from "../render/powerpoint";
import { chartPicture } from "./chart-picture";
import { buildPaneScene } from "./guarded-build";
import { INSERT_ORIGIN, placeOnCurrentSlide, type Placed } from "./slide-placement";

/**
 * Where a new chart goes, at what size, and the scene built for that size: the front half of an Insert, worked out
 * for the slide the user is looking at WHEN IT RUNS.
 *
 * It runs once when Insert is pressed and once more if the user moved to another slide while a question was open
 * (`replanIfMoved`). The second run exists because the first one's answer is about a slide the user has left.
 */
export interface InsertPlan {
  /** The pane's config with the size the chart will be drawn at. */
  cfg: ChartConfig;
  at: Placed;
  /** What the slide already holds; `null` when the host would not say. */
  occupied: Rect[] | null;
  scene: Scene;
  sceneShapes: number;
}

/** A plan made again for another slide, with the picture (or the reason for none) made from its scene. */
export type ReplannedInsert = InsertPlan & { pic: Awaited<ReturnType<typeof chartPicture>> };

/**
 * Read the selection, let go of it, place the chart and build its scene.
 *
 * The selection is read first and then dropped: two published web bugs fire on exactly this flow and both need a shape
 * to still be selected while we draw (office-js#2775 deletes the selected shape when a text box is added, and
 * office-js#3698 refuses a picture insert while one is selected). Not dropped when the read ANSWERED with nothing
 * selected, which is 760-876ms saved (see `readInsertSelection`). `moved` is absent on the placeholder branch, and
 * deliberately: the user picked that position themselves.
 *
 * `base` is the pane's own config, not one already resized to a slide: a size fitted to a crowded slide must not
 * be carried to a roomy one.
 */
export async function planInsert(base: ChartConfig): Promise<InsertPlan> {
  const { bounds, empty: nothingSelected } = await readInsertSelection();
  const intoPlaceholder = !!bounds && bounds.width > 40 && bounds.height > 40;
  if (!nothingSelected) await dropShapeSelection();
  let occupied: Rect[] | null = null;
  let at: Placed;
  if (intoPlaceholder) at = { left: bounds.left, top: bounds.top, width: bounds.width, height: bounds.height };
  else ({ at, occupied } = await placeOnCurrentSlide(base));
  const cfg = { ...base, width: at.width, height: at.height };
  const scene = buildPaneScene(cfg);
  return { cfg, at, occupied, scene, sceneShapes: estimateOfficeShapes(scene) };
}

/** Which slide the user is on now, for `replanIfMoved`: the read is cheap and only the slow path makes it. */
export const slideShowing = (): Promise<string | null> => readSelectedSlideId();

/**
 * The plan for the slide the user is on NOW, or `undefined` when they are where they were.
 *
 * "Here" means the slide the user sees when they answer. A question can stay open for as long as they like, and they
 * can move to another slide meanwhile (or the slide they pressed on can be deleted, which moves them); the plan made
 * for the old slide put the chart into ITS free corner, scaled to ITS neighbours and with a note about them, on a slide
 * that had none of those. The selection is read again too, for the same reason: what is selected now is on the new
 * slide, and a selected shape there is what the two web bugs in `planInsert` need.
 *
 * `undefined` also when either read would not answer: not knowing is not moving, and the chart goes where it was
 * going. The slide is not asked about again if it is crowded too: the user has answered once.
 */
export async function replanIfMoved(shown: string | null, base: ChartConfig): Promise<ReplannedInsert | undefined> {
  if (shown === null) return undefined;
  const now = await slideShowing();
  if (now === null || sameSlide(now, shown)) return undefined;
  const plan = await planInsert(base);
  return { ...plan, pic: await chartPicture(plan.cfg, plan.scene) };
}

/** A selected slide's id up to its `#suffix`, which a host may attach to one read and not the other. */
const sameSlide = (a: string, b: string): boolean => a.split("#")[0] === b.split("#")[0];

/**
 * The plan for a slide of its own: nothing on it, so the chart takes the origin at the size it was asked for, with
 * nothing to say about neighbours.
 *
 * The plan made on the crowded slide is no use there. It had the chart scaled into that slide's free corner and
 * `moved: "beside"`, so a chart on its new blank slide came out shrunk and the note said "Placed beside what is on the slide
 * and scaled to fit". Worked out for the empty slide the answer is the ordinary one: full size, at the origin.
 */
export async function planOnOwnSlide(
  base: ChartConfig,
  was: ChartConfig,
): Promise<InsertPlan & { pic?: ReplannedInsert["pic"] }> {
  const size = { width: clampDim(base.width, DEFAULT_SIZE.width), height: clampDim(base.height, DEFAULT_SIZE.height) };
  const at = placeChart([], size, INSERT_ORIGIN, INSERT_ORIGIN, await slideSize());
  const cfg = { ...base, width: at.width, height: at.height };
  const scene = buildPaneScene(cfg);
  const plan = { cfg, at, occupied: [], scene, sceneShapes: estimateOfficeShapes(scene) };
  // A picture made at the crowded slide's size is made again only when this slide's size is not that.
  if (cfg.width === was.width && cfg.height === was.height) return plan;
  return { ...plan, pic: await chartPicture(cfg, scene) };
}
