/**
 * What this host can do: requirement-set gates and the capability checks built on them.
 */
import type { ExpectedItem, SlideSnapshot } from "../core/reconcile";
import type { Scene } from "../core/scene";

/** Every PowerPointApi set this host admits to, for the run log: the same verdict means different things on 1.4 and on 1.10. */
export function requirementSets(): string[] {
  return ["1.1", "1.2", "1.3", "1.4", "1.5", "1.6", "1.7", "1.8", "1.9", "1.10"].filter((v) => supports(v));
}

/**
 * Whether a readback that found slides and none of their slot tags is more likely the host being late than the slides being
 * untagged. Slide tags are PowerPointApi 1.3; below that every slide reads unclaimed by design and there is nothing to wait for.
 */
export function slotTagsLookUnpublished(snapshots: SlideSnapshot[], expected: ExpectedItem[]): boolean {
  return supports("1.3") && expected.length > 0 && snapshots.length > 0 && snapshots.every((s) => s.slot === null);
}

/**
 * `Shape.rotation` is PowerPointApi 1.10, which is also the manifest floor, so on every host the manifest admits this is always
 * true and the branches below it are unreachable. The gate stays on purpose: wrapping catches nothing, because Office.js proxy
 * setters do not throw synchronously. The assignment is a queued command the host rejects at the NEXT `context.sync()`, and that
 * sync carries the whole batch, so on a 1.8-1.9 host one rotated shape took down every pie, doughnut, sunburst, gauge, arrowhead
 * and diagonal line with it. Delete the gate and a future floor change re-arms that. `wantsAltText` reasons the same way about
 * `altTextDescription` (also 1.10).
 *
 * The floor is 1.10 so that every certified platform runs the measured path: at the old 1.8 floor only Mac builds could answer
 * `false` here, which made every branch below this gate Mac-only code on a different engine (JavaScriptCore, not Chromium).
 * Tests drive `supports()` directly rather than the shipped floor.
 */
export const canRotate = (): boolean => supports("1.10");

/**
 * The marks THIS host will silently drop from this scene, in the user's words (so the message can say "pie slices your PowerPoint
 * cannot draw"). Two node kinds need `Shape.rotation` and trace and draw nothing without it: a `wedge` (`addWedgeFan`) and an
 * `arrowhead`. A `line` segment does not belong here (`addSegment` falls back to a real line). `test/below-1-10-census.test.ts`
 * recomputes which charts lose what.
 */
export function marksThisHostWillDrop(scene: Scene): { what: string[]; nodes: number } {
  if (canRotate()) return { what: [], nodes: 0 };
  const wedges = scene.nodes.filter((n) => n.kind === "wedge").length;
  const arrows = scene.nodes.filter((n) => n.kind === "arrowhead").length;
  const what: string[] = [];
  // Slices first: they are the subject and the arrows the annotation, so the message reads worst-first.
  if (wedges) what.push(wedges === 1 ? "a pie slice" : `${wedges} pie slices`);
  if (arrows) what.push(arrows === 1 ? "an arrow" : `${arrows} arrows`);
  return { what, nodes: wedges + arrows };
}

/**
 * True when the host can paint pixels into a shape: `ShapeFill.setImage` is PowerPointApi 1.8. Same gate-not-wrap reasoning as
 * `canRotate`. At the 1.10 manifest floor it is always true; it is kept because the floor is a manifest value that can move.
 * Exported so a caller can skip a pointless rasterisation AND say so, rather than silently insert native shapes for an image.
 *
 * Only the undrawable-marks reason for a picture goes unreachable with the floor (`marksThisHostWillDrop` always returns empty).
 * The density rescue in `wantsAutoPicture` and the user-requested "insert as image" do not depend on requirement sets.
 */
export const canInsertPicture = (): boolean => supports("1.8");

/**
 * Whole-deck insert in ONE host call: `Presentation.insertSlidesFromBase64`. Drawing shape by shape means hundreds of queued
 * commands, each a chance for the web host to drop an add, stall a sync or refuse a group; a .pptx handed over as base64 has
 * grouping and tags in the file, one call to lose, and a slide-count delta proves whether it landed.
 *
 * The requirement set is probed rather than asserted because Microsoft's docs disagree on which set carries the method (1.2 or
 * 1.5). A host that advertises the set and lacks the method throws at the insert, which the caller takes as the fallback case.
 */
export function canInsertSlidesFromBase64(): boolean {
  return isPowerPointHost() && (supports("1.5") || supports("1.2"));
}

/** Whether this host can be told which SHAPE is selected: `Slide.setSelectedShapes` is PowerPointApi 1.5. */
export const canSelectShapes = (): boolean => supports("1.5");

/**
 * Whether the host will tell us when the user changes the selection. `DocumentSelectionChanged` is a Common API event, not a
 * PowerPointApi one, so it exists on hosts far below 1.5. Measured: the host ignores the NEXT call for about a second after any
 * selection or view move, which `view-settle.ts` waits out.
 */
export function canWatchSelection(): boolean {
  try {
    return typeof Office?.context?.document?.addHandlerAsync === "function";
  } catch {
    return false;
  }
}

/** True when the host advertises the given PowerPointApi requirement set. */
export function supports(version: string): boolean {
  try {
    return Office.context.requirements.isSetSupported("PowerPointApi", version);
  } catch {
    return false;
  }
}

/** True when running inside an Office host with the PowerPoint JS API. */
export function isPowerPointHost(): boolean {
  return typeof Office !== "undefined" && typeof PowerPoint !== "undefined" && !!Office.context?.host;
}
