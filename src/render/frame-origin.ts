/**
 * Where a chart's frame sits on the slide, and holding its anchor still while it is rewritten.
 */
import { loadedValue, tagValue } from "./office-proxy-read";
import type { Scene } from "../core/scene";
import type { ChartConfig } from "../core/types";
import { sceneFingerprint, sceneInkOffset } from "../core/scene-diff";
import { trace } from "../core/trace";
import type { EditTarget, InsertOptions } from "./render-types";
import { buildStoredScene } from "./scene-limit";
import { configTagValue, isGroupShape } from "./chart-tags";

/** A frame origin on the slide, as `frameOriginAt` answers it. */
export type Frame = { left: number; top: number };

/**
 * Where the chart's corner is after an in-place edit, if it is not where the origin tag says it should be.
 *
 * The tag is `[frameLeft, frameTop, cornerLeft, cornerTop]` and the next update reads a drag as `liveCorner - recordedCorner`, so
 * nothing but a drag may move the corner. An in-place edit that moves the shape the corner is read from (a group's bounding box
 * grows when the tallest bar is raised) would be read as a drag and shift the changed shapes, compounding edit by edit. The
 * redraw route re-records the corner in `groupAndTagAll`.
 *
 * What is compared is the OFFSET from frame to corner (the scene's ink margin): a drag moves both and leaves it alone. When it
 * changed, the answer is the target as the redraw would have returned it: the frame the edit was drawn at and the corner it left.
 * `undefined` means nothing to rewrite (or no origin); "unreadable" means the shape's position could not be read.
 */
export function cornerAfterEdit(
  target: EditTarget,
  old: PowerPoint.Shape,
  dx: number,
  dy: number,
): EditTarget | "unreadable" | undefined {
  const o = target.origin;
  const left = loadedValue(() => old.left);
  const top = loadedValue(() => old.top);
  if (!o) return undefined;
  if (typeof left !== "number" || typeof top !== "number") return "unreadable";
  const shifted =
    Math.abs(left - dx - (o.anchorLeft - o.left)) > 0.01 || Math.abs(top - dy - (o.anchorTop - o.top)) > 0.01;
  if (!shifted) return undefined;
  return { ...target, left, top, origin: { left: dx, top: dy, anchorLeft: left, anchorTop: top } };
}

/**
 * Where a scene's origin lands on the slide. The draw and the in-place update must write the identical number, or an edit moves
 * every changed shape by the difference, so the defaults (60, 90) live here once.
 */
export function frameOrigin(opts: InsertOptions): { dx: number; dy: number } {
  return { dx: opts.left ?? 60, dy: opts.top ?? 90 };
}

/**
 * The frame origin a chart is redrawn at, given where its tagged shape sits NOW: the recorded origin (`CHART_ORIGIN_TAG`) shifted
 * by how far the shape has moved from its recorded anchor, so a dragged chart follows the drag. `at` is the shape's own
 * `left`/`top` and is NOT an origin (it is offset from the frame by the scene's ink margin); with no usable origin tag it is the
 * only number left and is used as is.
 */
export function frameOriginAt(target: EditTarget, at: { left: number; top: number }): { left: number; top: number } {
  const o = target.origin;
  return {
    left: o ? o.left + (at.left - o.anchorLeft) : at.left,
    top: o ? o.top + (at.top - o.anchorTop) : at.top,
  };
}

/** How near an origin tag's anchor must be to its frame origin to be the same number (as in `cornerAfterEdit`). */
const ANCHOR_HAIR = 0.01;

/**
 * The anchor of an origin tag the old deck builder wrote, read as the group's own corner.
 *
 * `frameOriginAt` reads a drag as `live - anchor`, which is right only if the anchor is where the GROUP's corner was: the frame
 * origin plus the scene's ink offset. The old generated-deck writer stored the frame origin as the anchor too (`[dx, dy, dx, dy]`),
 * so for any chart whose ink does not start at the frame origin the first edit read the ink offset as a drag and moved the chart
 * by it. Such a tag is recognised by its signature (anchor equal to origin while the scene's ink offset is not) and mended to
 * origin + offset. Every other tag comes back as it came, the same object.
 *
 * The signature is trusted only while the engine draws the chart as it did: the offset comes from `buildChart` as it is today, and
 * the stored scene fingerprint says whether that is still the scene on the slide. Different, missing or unread, the tag is left
 * alone, which is what the update did before the mend. Declining is the safe direction: without the fingerprint some
 * configs would be mended into a corner the chart never had.
 *
 * The offset is that of the config STORED on the shape, not the one being drawn: the group on the slide is what the stored config
 * drew, and the edit in hand may change it (adding a title makes it zero). Both numbers come out of one tag string, so host
 * rounding cannot make a good tag look legacy.
 *
 * Groups only: a picture's corner IS the frame origin, so a picture of an untitled chart already has anchor equal to origin and a
 * nonzero offset, and is right. The fingerprint cannot tell it from a drawn chart; only the shape type does.
 *
 * A one-shape chart the old builder tagged directly (an empty chart's baseline line, say) is left unmended, a known residual:
 * nothing in this file reads a shape's type beyond "is it a group", and a rule built on a guess about the host would walk a
 * picture that is right today.
 *
 * Not reached when the resolve sync was refused: `reReadRefusedShapes` re-acquires the entry with its original tag proxies and
 * no config to read, so the tag comes back as it came and the chart moves by its ink offset on its first edit, as before the
 * mend. `test/fix-v4-legacy-origin-anchor.test.ts` pins this.
 *
 * Not written back: the tag stays as it was until an edit (`cornerAfterEdit`) or a redraw (`groupAndTagAll`) records a new corner.
 */
export function withTrueAnchor<I extends { target: EditTarget }>(
  it: I,
  old: PowerPoint.Shape,
  stored: PowerPoint.Tag | undefined,
  storedScene: PowerPoint.Tag | undefined,
): I {
  const o = it.target.origin;
  const config = stored && configTagValue(stored);
  const drawn = storedScene && tagValue(storedScene);
  if (!o || !config || !drawn || !isGroupShape(old)) return it;
  if (Math.abs(o.anchorLeft - o.left) >= ANCHOR_HAIR || Math.abs(o.anchorTop - o.top) >= ANCHOR_HAIR) return it;
  let scene: Scene;
  try {
    scene = buildStoredScene(JSON.parse(config) as ChartConfig);
  } catch {
    return it;
  }
  // A different scene means today's ink offset may not be the group's.
  if (sceneFingerprint(scene) !== drawn) return it;
  const ink = sceneInkOffset(scene);
  if (!ink || (Math.abs(ink.x) < ANCHOR_HAIR && Math.abs(ink.y) < ANCHOR_HAIR)) return it;
  trace("update", "a legacy origin anchor, read as the group's own corner", {
    origin: [o.left, o.top],
    ink: [ink.x, ink.y],
    slideId: it.target.slideId,
  });
  return { ...it, target: { ...it.target, origin: { ...o, anchorLeft: o.left + ink.x, anchorTop: o.top + ink.y } } };
}
