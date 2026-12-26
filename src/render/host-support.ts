/**
 * What this host can do: requirement-set gates and the capability checks built on them.
 */
import type { ExpectedItem, SlideSnapshot } from "../core/reconcile";
import type { Scene } from "../core/scene";

/**
 * Every PowerPointApi set this host admits to.
 *
 * Half of what the add-in does is gated on these, so a run log or an answer
 * sheet that does not carry them cannot be read: the same verdict means
 * different things on 1.4 and on 1.10.
 */
export function requirementSets(): string[] {
  return ["1.1", "1.2", "1.3", "1.4", "1.5", "1.6", "1.7", "1.8", "1.9", "1.10"].filter((v) => supports(v));
}

/**
 * Whether a readback that found slides and none of their slot tags is more likely
 * the host being late than the slides being untagged. See `reconcileDeck`.
 * Slide tags are PowerPointApi 1.3; below that every slide reads unclaimed by
 * design and there is nothing to wait for.
 */
export function slotTagsLookUnpublished(snapshots: SlideSnapshot[], expected: ExpectedItem[]): boolean {
  return supports("1.3") && expected.length > 0 && snapshots.length > 0 && snapshots.every((s) => s.slot === null);
}

/**
 * `Shape.rotation` is PowerPointApi **1.10**, and since 2026-09-13 so is the
 * manifest floor — so on every host the manifest now admits this is **always
 * true**, and the branches below it are unreachable.
 *
 * IT STAYS ANYWAY, and deliberately. The gate is what made the degradation
 * safe, and the reasoning has to survive the floor moving: wrapping catches
 * nothing, because Office.js proxy setters do not throw synchronously. The
 * assignment is a queued command the host rejects at the NEXT `context.sync()`,
 * and that sync carries the whole batch — so on a 1.8–1.9 host a single rotated
 * shape took down every pie, doughnut, sunburst, gauge, arrowhead and diagonal
 * line with it, instead of degrading. Delete the gate and a future floor
 * change silently re-arms that. `wantsAltText` applies the same reasoning to
 * `altTextDescription` from the same 1.10 set.
 *
 * **WHY THE FLOOR MOVED, because it is the opposite of the obvious reason.**
 * At the 1.8 floor the only hosts that could install AND answer `false` here
 * were **Mac 16.96 through 16.104** — the web reports 1.10, every serviced
 * Windows channel is past 2601, and volume-licensed/LTSC and iPad cannot
 * install at either floor. That made every branch below this gate — the wedge
 * fan bailing out, `marksThisHostWillDrop`, the whole
 * `pictureForUndrawableMarks` path — Mac-only code on the one platform with
 * zero readings and a different engine (WKWebView / JavaScriptCore, where
 * Windows and the web are both Chromium). A lower floor did not hedge the Mac
 * risk, it concentrated it. At 1.10 every certified platform runs the path that
 * 425+ web rounds and the Windows desktop reading actually measured.
 *
 * The tests for this gate drive `supports()` directly rather than the shipped
 * floor, so they still mean something now that the floor answers for them.
 */
export const canRotate = (): boolean => supports("1.10");

/**
 * The marks THIS host will silently drop from this scene, in the user's words.
 *
 * Two node kinds need `Shape.rotation`, and both trace and return nothing
 * without it: a `wedge` (`addWedgeFan`) and an `arrowhead`. A `line` segment
 * does NOT belong here — `addSegment` falls back to a real line and still
 * draws — and neither does anything else, which is why this asks the node kinds
 * rather than guessing from the chart kind.
 *
 * MEASURED ACROSS THE SHIPPED DECK, 2026-08-31: 18 of 123 charts lose ink below
 * 1.10, and 9 of them lose their subject — pie 4/4, doughnut 2/2, sunburst 2/2 and
 * the radial-bar radar keep nothing but their labels, because the wedge IS the chart. The other 9
 * (gantt, stacked, waterfall, scatter, radar) lose annotation arrows and keep
 * their marks. Elements are not in that count: a Harvey ball is an empty ring at
 * every fraction between 1% and 99%, and a table `[up]`/`[down]` cell keeps its
 * text and loses its glyph.
 *
 * Not urgent for PowerPoint on the web, which reports 1.10. This is desktop,
 * Mac, and every volume-licensed build, where 1.10 is absent permanently.
 *
 * The WORDS are the point of returning them. "This chart needs pie slices your
 * PowerPoint cannot draw" is actionable; "wedge nodes were dropped" is not.
 */
export function marksThisHostWillDrop(scene: Scene): { what: string[]; nodes: number } {
  if (canRotate()) return { what: [], nodes: 0 };
  const wedges = scene.nodes.filter((n) => n.kind === "wedge").length;
  const arrows = scene.nodes.filter((n) => n.kind === "arrowhead").length;
  const what: string[] = [];
  // Slices first: where both are present the slices are the subject and the
  // arrows are the annotation, and a message reads best worst-first.
  if (wedges) what.push(wedges === 1 ? "a pie slice" : `${wedges} pie slices`);
  if (arrows) what.push(arrows === 1 ? "an arrow" : `${arrows} arrows`);
  return { what, nodes: wedges + arrows };
}

/**
 * True when the host can paint pixels into a shape: `ShapeFill.setImage` is
 * PowerPointApi **1.8** (@types/office-js: "Sets the fill formatting of the
 * shape to an image. This changes the fill type to `PictureAndTexture`") and the
 * manifests admit hosts from **1.10** since 2026-09-13. Same gate-not-wrap
 * reasoning as `canRotate`.
 *
 * **AT THE CURRENT FLOOR THIS IS ALWAYS TRUE**, and now with room to spare —
 * the floor is 1.10 and the requirement is 1.8. It is kept rather than inlined
 * for the reason the gate was written: the floor is a manifest value that has
 * moved twice in one day, and a gate that is presently constant is free,
 * whereas rediscovering why the picture fallback vanished would not be. Its
 * tests drive `supports()` directly instead of relying on the shipped floor —
 * see `test/office-render.test.ts`.
 *
 * ONE of its callers goes unreachable with the floor, and it is worth being
 * precise about which. The UNDRAWABLE-MARKS path (`chart-picture.ts`, beside
 * `marksThisHostWillDrop`) cannot fire any more: at a 1.10 floor `canRotate()`
 * is always true, so that function always returns empty. Everything else stays
 * live — the DENSITY rescue in `wantsAutoPicture`, which rasterises a chart
 * with too many shapes for the host to swallow and has nothing to do with
 * requirement sets, and the user-requested "insert as image" path, which is a
 * choice rather than a fallback. Do not read "the picture fallback is gone" off
 * the floor change; only one of the three reasons to make a picture is.
 *
 * Exported so a caller can skip a pointless rasterisation AND say so: an image
 * insert that silently became native shapes is the failure mode that would be
 * undiagnosable from a bug report.
 */
export const canInsertPicture = (): boolean => supports("1.8");

/**
 * Whole-deck insert in ONE host call: `Presentation.insertSlidesFromBase64`.
 *
 * Everything else in this file draws a chart the only way Office.js allows —
 * shape by shape, batch by batch, sync by sync — and that is precisely what
 * PowerPoint on the web cannot be trusted with. A 12-item run issues 19 slide
 * adds and hundreds of queued commands, and every one of them is a chance for
 * the host to drop an add, stall a sync past its timeout, or refuse a group.
 * The 2026-07-30 run took 680 seconds and shipped duplicate slides.
 *
 * A .pptx handed over as base64 has none of those failure surfaces. The
 * grouping is in the file. The tags are in the file. There is one call to
 * lose, and a slide-count delta proves whether it landed.
 *
 * The requirement set is deliberately probed rather than asserted: Microsoft's
 * own docs disagree about which set carries this method (the 1.2 "what's new"
 * page announces slide insertion; the API reference cites 1.5), and the
 * manifests admit hosts from **1.10** since 2026-09-13 — which is above both
 * candidates, so the disagreement no longer bites at the shipped floor. The
 * probe stays anyway: it was written because the DOCS disagree, and raising a
 * floor does not settle a documentation conflict. A host that
 * advertises the set and lacks the method throws at the insert, which the caller
 * takes as the fallback case.
 */
export function canInsertSlidesFromBase64(): boolean {
  return isPowerPointHost() && (supports("1.5") || supports("1.2"));
}

/**
 * Whether this host can be told which SHAPE is selected.
 *
 * `Slide.setSelectedShapes` is PowerPointApi **1.5** — the same set this add-in
 * already needs for `getSelectedShapes` and `setSelectedSlides`, so in practice
 * a host that can read the selection can also set it. It is gated anyway
 * because "in practice" is how the last four host assumptions were written.
 */
export const canSelectShapes = (): boolean => supports("1.5");

/**
 * Whether the host will tell us when the user changes the selection.
 *
 * `DocumentSelectionChanged` is a **Common API** event, not a PowerPointApi
 * one — so it is available on hosts far below 1.5, and, more to the point, it
 * does not go through the selection subsystem that a programmatic
 * `setSelectedShapes` was thought to wedge (measured 2026-12-22: the host ignores
 * the NEXT call for about a second after any selection or view move, which
 * `view-settle.ts` now waits out; it is not a permanent wedge). The pane has used it for the
 * "An SSF chart is selected on the slide." banner all along.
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
