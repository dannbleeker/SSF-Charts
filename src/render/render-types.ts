/**
 * The option and target types the renderer's public functions share.
 */
import { loadedValue } from "./office-proxy-read";

export interface InsertOptions {
  /** Top-left of the chart frame on the slide, in points. */
  left?: number;
  top?: number;
  /**
   * Draw onto THIS slide instead of the one the user is looking at.
   *
   * The insert path targets the selection, which is right for a user pressing
   * Insert and wrong for a recovery: when an in-place update has already
   * deleted a chart and then failed to redraw it, the replacement has to go
   * back to the slide the chart came from, whatever is on screen by then.
   * Falls back to the selected slide when the deck's own listing no longer
   * holds the id. If the listing itself cannot be read the id is tried as given,
   * and a slide that is not there fails the draw rather than falling back.
   */
  slideId?: string;
  /**
   * Fingerprint of the scene being drawn, written alongside the config tag.
   *
   * Set by whoever HAS the scene — the tagging pass only sees `opts`. Absent is
   * fine and means the chart's next update takes the redraw, which is what
   * every chart drawn before this existed will do once, on its first edit.
   */
  sceneTag?: string;
  /** Group the shapes after insertion (default true). */
  group?: boolean;
  fontFamily?: string;
  /**
   * Serialized chart model stored as a tag on the inserted group
   * (PowerPointApi 1.3+), so a future version can re-open and re-edit
   * the chart — the think-cell "live chart" pattern.
   */
  tagData?: string;
  /**
   * Accessible description set on the chart group (Shape.altTextDescription), so
   * a screen reader announces the chart in PowerPoint instead of reading a pile
   * of unnamed shapes. Comes from the scene's `desc` (see describeChart).
   */
  altText?: string;
  /** Accessible title (Shape.altTextTitle); comes from the chart title. */
  altTitle?: string;
  /**
   * Batch size for renderShapesChunked: the CEILING, and when given also the fixed start (no ramp from three).
   * Defaults to SHAPES_PER_SYNC (10), the one ceiling for every slide, with the first sync small and the size
   * following the measured time per shape (`batch-pace.ts`): PowerPoint web stops answering when a batch is too big,
   * on an off-screen slide as well (40 never answered, 2026-12-23). No product
   * path passes a different value; a test passes a smaller one to force batches.
   */
  shapesPerSync?: number;
  /**
   * A PNG of the WHOLE scene, base64. Accepts a bare payload, a `data:` URI, or
   * the prefix-without-scheme form the skill's pptxgen path emits
   * (`image/png;base64,…`) — `barePng` normalises all three, because Office.js
   * wants the bare payload ("A string that is a Base64 encoding of the image
   * data", @types/office-js).
   *
   * When set, AND the host advertises PowerPointApi 1.8 (`ShapeFill.setImage`),
   * AND the payload is under MAX_PICTURE_BASE64, the chart is inserted as ONE
   * picture shape instead of the scene's nodes. Otherwise it is ignored and the
   * native-shape path runs unchanged — see `wantsPicture`.
   *
   * The raster MUST be of the same scene that sizes the box: the rect is
   * `scene.width` x `scene.height` points, so a caller that resizes between
   * rasterising and inserting distorts the chart. Never stored in ChartConfig
   * and therefore never in a shape tag — it is derived from the config at
   * insert time and thrown away.
   */
  pictureBase64?: string;
}

/**
 * WHAT AN UPDATE (OR AN INSERT) LEFT ON THE SLIDE, as fields of the target it hands back. ONE declaration, so that every layer
 * that carries the answer (the target, the pane's notes, a deck-wide run's totals, Explode's note, what a stripped target drops)
 * names the same fields: `UPDATE_LEFT_KEYS` lists them and the compiler holds that list to this interface, so a field added
 * here and not there fails to build, and `test/update-left-is-carried-whole.test.ts` fails when a layer does not carry one.
 * Each is an ANSWER (output only, like `EditTarget.size`: a target handed back in has it stripped) except `looseShapes` and
 * `looseUngrouped`, which the target KEEPS because the next update reads them (`unlistedLoose`).
 */
export interface UpdateLeft {
  /**
   * An UNGROUPED chart whose list of parts could not be saved, though its config was: the chart is
   * on the slide and the pane can edit it, but an Update will delete only its anchor and leave the
   * rest of the old chart beside the new one, because Update never deletes a shape nobody listed.
   * Set by Insert (see `keepPartsListed`); OUTPUT ONLY, like `size`.
   */
  partsUnlisted?: true;
  /**
   * `partsUnlisted` when the write of the list never got an answer (its sync timed out): it may have landed, so the next Update
   * MAY leave the old shapes. Never set with `partsUnlisted`. OUTPUT ONLY, like `size`.
   */
  partsUnlistedUnknown?: true;
  /**
   * How many of this chart's shapes the host would not take into its group: the chart was grouped from the
   * subset the host named (a short id read), and these sit loose beside the group, inside the chart's box. They
   * cannot be listed (the ids the host will not read back are the only ones the draw holds), so an Update cannot take
   * them; one asked with this target says so (`leftBehind`). Set by Insert and by an Update's redraw; OUTPUT ONLY,
   * and kept on the target the caller hands back, which is how the next Update knows, EXCEPT when
   * `looseUngrouped` is set: then no group held the chart at all and the count is only the note for the operation
   * that drew it.
   */
  looseShapes?: number;
  /**
   * `looseShapes` counts the shapes of a chart that ended up UNGROUPED (addGroup refused, the grouping sync failed,
   * no member handle), not the leftovers of a subset group. Those shapes are on the chart's parts list (or the chart
   * is `partsUnlisted`), so a later Update deletes them with the list and must not read `looseShapes` as shapes
   * nothing deleted. OUTPUT ONLY; `unlistedLoose` is the one reader that honours it.
   *
   * The count leaves out the chart's ANCHOR, the shape that carries (or would carry) its settings. When the settings were
   * refused too (`lost`), the anchor is one more loose shape: the notes count it from `lost` (`looseAsCounted`), and the
   * target is not changed, so a target handed back in is never counted twice.
   */
  looseUngrouped?: true;
  /**
   * How many other shapes the chart an Update just redrew had, when it was ungrouped and carried no
   * parts list, so only its anchor could be removed and the rest were LEFT on the slide. An estimate
   * from the chart's own config; absent when nothing was left. OUTPUT ONLY, like `size`.
   */
  leftBehind?: number;
  /**
   * How many shapes of the OLD chart an Update that redrew it left on the slide, counted from the slide and not
   * estimated: the shapes its parts list named that it could not prove its own (a short or hollow read withholds
   * the proof) and found still there, plus the old group's loose shapes (`looseShapes` on the target it was handed).
   * Said with `leftBehind`'s sentence. Absent when nothing was left. OUTPUT ONLY, like `size`.
   */
  leftKept?: number;
  /** Shapes were left but the count could not be bounded or believed (a hostile or huge config): said without a number. */
  leftBehindUnknown?: true;
  /**
   * The listing behind the redraw's delete was not the whole slide, so whether the OLD chart was removed is not known: it may
   * still be on the slide under this one. Set with `leftBehindUnknown` and in place of the numbers that assume the delete
   * worked (`leftBehind`, and the part of `leftKept` counted off the listing). Set WITH `oldNotRemoved` when the listing named
   * some of the old shapes and is not proven whole: that count is then a MINIMUM and of the rest nothing is known. OUTPUT ONLY,
   * like `size`.
   */
  oldUnconfirmed?: true;
  /**
   * How many of the shapes an Update deleted to replace this chart were STILL on the slide when the redraw
   * landed: the host took `delete()` without error and did not do it (`Shape.delete` is silent), so the old
   * chart sits under the new one. Read off a listing queued with the redraw's first sync, so it costs none.
   * Absent when they are gone or the listing was not answered. The pane says so; nothing extra is deleted.
   * OUTPUT ONLY, like `size`.
   */
  oldNotRemoved?: number;
  /**
   * How many shapes the host's REFUSED picture left on the slide: the rectangle it created and would not name, whose cleanup
   * delete was ignored. Counted off a listing proven whole and compared with the slide before the picture. They sit loose
   * beside the chart. Absent when none stayed. OUTPUT ONLY, like `size`.
   */
  pictureLeft?: number;
  /**
   * How many shapes of a SECOND COPY of the new chart stay on the slide: the first draw was answered, listed as missing, drawn again, and
   * then showed up late beside the repair. Removed when it can be; this counts what could not be. OUTPUT ONLY, like `size`.
   */
  secondCopy?: number;
  /** `pictureLeft` when no listing proven whole could say: the refused picture's rectangle may still be on the slide. OUTPUT ONLY. */
  pictureLeftUnknown?: true;
}

/**
 * Every field of `UpdateLeft`, as a record the compiler holds to the interface: a field missing here (or extra) is a type error.
 * "answer": what the update said, which a target handed back in must not echo. "kept": stays on the target for the next update.
 */
export const UPDATE_LEFT_KEYS: Record<keyof UpdateLeft, "answer" | "kept"> = {
  partsUnlisted: "answer",
  partsUnlistedUnknown: "answer",
  looseShapes: "kept",
  looseUngrouped: "kept",
  leftBehind: "answer",
  leftKept: "answer",
  leftBehindUnknown: "answer",
  oldUnconfirmed: "answer",
  oldNotRemoved: "answer",
  pictureLeft: "answer",
  secondCopy: "answer",
  pictureLeftUnknown: "answer",
};
const leftKeys = Object.keys(UPDATE_LEFT_KEYS) as (keyof UpdateLeft)[];

/** The fields of `UpdateLeft` that `x` carries (a falsy one is absent): what a layer hands on instead of picking fields by hand. */
export function updateLeftOf(x: Partial<UpdateLeft> | undefined): Partial<UpdateLeft> {
  const out: Record<string, unknown> = {};
  for (const k of leftKeys) if (x?.[k]) out[k] = x[k];
  return out as Partial<UpdateLeft>;
}

/** Whether `x` carries an answer a previous update left on it, which is never a question. */
export function hasUpdateAnswer(x: Partial<UpdateLeft>): boolean {
  return leftKeys.some((k) => UPDATE_LEFT_KEYS[k] === "answer" && !!x[k]);
}

/** `x` without the answers of a previous update (what it kept for the next one stays). */
export function withoutUpdateAnswer<T extends Partial<UpdateLeft>>(x: T): T {
  const rest: Record<string, unknown> = { ...x };
  for (const k of leftKeys) if (UPDATE_LEFT_KEYS[k] === "answer") delete rest[k];
  return rest as T;
}

export interface EditTarget extends UpdateLeft {
  slideId: string;
  shapeId: string;
  left: number;
  top: number;
  /**
   * The rest of the chart's shapes when it is UNGROUPED — read back from the
   * parts tag, so an in-place update deletes the whole chart. See
   * CHART_PARTS_TAG.
   */
  partIds?: string[];
  /**
   * The DRAW NONCE the chart's anchor held when this target was read or written (`CHART_DRAW_TAG`): new for every
   * anchor, so it tells a shape that still IS this chart's anchor from another real chart that took the id after
   * the anchor was deleted (a paste, a Ctrl+D copy). `ownAnchors` requires the shape's own to equal it. Absent on
   * a chart whose nonce was never written or read (an older build's chart, a scan that refused an over-long value): the
   * proof is then the config tag's presence AND the shape holding no draw tag (key only). Every chart this build draws
   * or repairs holds a draw tag, so a nonce-less target never passes for another chart that took its id. A shape with no
   * nonce under a target that has one is not that anchor. A repair by the settle pass writes the nonce with the config
   * and hands it back in the target, so a chart whose tag write was refused and then settled is not nonce-less.
   */
  nonce?: string;
  /**
   * The frame origin the chart was drawn at, from CHART_ORIGIN_TAG. Present on
   * charts inserted since that tag existed; an in-place update re-renders here
   * so it lands where it already is instead of walking across the slide.
   */
  origin?: { left: number; top: number; anchorLeft: number; anchorTop: number };
  /**
   * Why this target cannot be used to edit the chart again — absent when it can.
   *
   * The chart is ON THE SLIDE in both cases. What is missing is the ability to
   * come back to it, and it used to go missing silently, in green:
   *
   * - `"no-config"` — the shapes landed but `POWERCHART_CONFIG` did not.
   *   `groupAndTagAll` has always answered this honestly (`tagged`), and the
   *   answer had nowhere to go: `EditTarget` carried no such field, so the demo
   *   path (which has a repair pass) consumed it and the everyday insert and
   *   in-place update (which have none) did not. The user gets "Done." in
   *   green, clicking the chart says "the selection is not an SSF chart", and
   *   reopening the deck loses the config permanently. A real host produced
   *   this four times in one run.
   * - `"unknown-shape"` — the chart was redrawn and the host would not say
   *   where. **`shapeId` names the shape this same call already deleted**, so
   *   it must not be kept: the next update would resolve a dead id, or worse,
   *   resolve a group member and draw a second chart over the rest. There is no
   *   correct id to return here — the new one was never read back — so the
   *   honest move is to say the target is spent.
   *
   * Kept as a reason rather than a boolean because the two need different
   * sentences: one says "your chart is fine but not editable", the other says
   * "the pane has lost track of it".
   */
  lost?: "no-config" | "unknown-shape";
  /**
   * The size the chart was redrawn at when that is NOT the size the caller's
   * scene was built at — absent on every other update.
   *
   * It is the person's own resize, kept: the update found the chart stretched on
   * the slide, drew it again at that size, and wrote that size into the config
   * tag (see `keepResizedSize`). The caller's copy of the config still names the
   * size the chart was DRAWN at, so its next edit would be built at the old
   * size and redraw the chart back to it. This is how the caller finds out; the
   * pane takes it over as its own width and height.
   *
   * OUTPUT ONLY: a target handed back in has it stripped, so it is never echoed.
   */
  size?: { width: number; height: number };
}

/**
 * What `updateChartsInSlides` answers: the targets of the charts it resolved,
 * exactly as it has always returned them, and which of the charts it was ASKED
 * about each one is.
 *
 * The list alone could not say. A chart whose slide or shape the host would not
 * resolve is dropped from it, one a Stop came before is in it with the target it
 * went in with, and so is a chart written in place where it stands — so a caller
 * holding N charts and getting fewer than N back could pair them up by position
 * only where nothing had been dropped. `followRescale` was that caller: a slide
 * with two asked charts and one answer left the pane unable to tell a chart that
 * was redrawn (its id is dead) from one that was never touched (its id is live),
 * and it could only say it did not know.
 *
 * `perItem` is one entry per chart asked, in the order asked:
 *
 * - **a target** — the chart was written: redrawn, or updated in place. It is
 *   the entry the list carries for it, `lost` and all, so a chart whose delete
 *   committed and whose redraw then failed answers with its spent target
 *   (`unknown-shape`), not with `null`.
 * - **`null`** — the call never touched it: the host would not resolve its slide
 *   or its shape, a Stop came before it, or a redraw failed before the delete
 *   committed. The target the caller passed in is still the truth about it.
 *
 * A property on the list rather than a different return, so every caller that
 * reads the targets keeps reading them. Not enumerable, so the list is still
 * exactly what a comparison, a spread or `JSON.stringify` sees it as.
 */
/** What an update that returned `null` says about why, beyond "gone": see `UpdatedTargets.unconfirmed` and `.settingsGone`. */
export interface UpdateAnswer {
  unconfirmed?: boolean;
  settingsGone?: boolean;
}

export type UpdatedTargets = EditTarget[] & {
  readonly perItem: readonly (EditTarget | null)[];
  /**
   * The places, in what was asked, of the charts the update could not CONFIRM: the host would not say whether the
   * shape under the remembered id is still the chart (a refused read, a failed confirmation sync). They are not gone:
   * nothing was drawn, deleted or written for them, and their targets are still the truth. Their `perItem` is `null`.
   * Never set for a shape that answered as another (a deleted chart, or one whose id another shape took): that is gone.
   */
  readonly unconfirmed: readonly number[];
  /**
   * The places, in what was asked, of the charts whose remembered shape is THERE and answered that it holds no chart
   * settings (a chart whose settings tag write was refused, or another shape that took the id). Nothing was drawn, deleted
   * or written for them; their `perItem` is `null`. Not gone, and not found either: the add-in cannot find the chart by its
   * settings, so the pane says to check the slide before inserting it again.
   */
  readonly settingsGone: readonly number[];
};

/**
 * Where an insert has got to. A host that stops answering does not throw — the
 * sync promise simply never settles — so without this a stall is
 * indistinguishable from slow work, and there is nothing to report but a
 * spinner. Every phase is named so the pane can say which one it died in.
 */
export type InsertPhase = "context" | "queue" | "commit" | "group" | "done";

/**
 * A slide reference that is RE-ACQUIRED on every call, never held.
 *
 * This is the crux of drawing onto a freshly-added slide. `slides.getItemAt(i)`
 * is a positional proxy, and the moment the host resolves one Office.js rewrites
 * its object path to `getItem(id)` (`createChildItemObjectPathUsingIndexerOr-
 * GetItemAt` / `fixObjectPathIfNecessary` in office-js). For a slide that was
 * just `add()`ed, PowerPoint on the web returns an id that does not round-trip
 * through `getItem`, so every *later* use of that same proxy throws "InvalidParam
 * passed to GetItem(id)" (code 5010). A *brand-new* `getItemAt(i)` proxy has not
 * been resolved, so it is still positional and executes cleanly — which is why
 * the fix is to call this thunk again for each sync-batch instead of holding one
 * proxy across them. Pre-existing slides never hit this (their id round-trips),
 * which is why inserting onto the current slide and editing in place always
 * worked.
 */
export type SlideThunk = () => PowerPoint.Slide;

/**
 * Group the inserted shapes and persist the config tag for ANY number of charts
 * — grouping in one sync, tagging in a second, however many charts there are.
 *
 * Two properties, and the ORDER of these syncs is what buys them:
 * - A host that lacks grouping (e.g. PowerPoint on the web) or tags must never
 *   roll back the already-committed shapes. So the shapes must already be
 *   committed (a prior context.sync) before this runs, and group/tag get their
 *   own syncs after.
 * - Round-trips must not scale with the chart count. Each sync is a trip to
 *   PowerPoint; a per-chart sync is what made Same Scale 4N of them.
 *
 * The cost of batching is granularity: one chart's addGroup throwing now leaves
 * every chart in the batch ungrouped rather than just its own. That is the same
 * outcome the per-chart catch already produced, just wider — and in both cases
 * the charts are on the slide, because their shapes committed a phase earlier.
 */
/**
 * Where a chart's tagged shape ended up — PLAIN VALUES, read off the proxy
 * while it was still readable.
 *
 * Never the proxy itself, and that distinction is the bug this type exists to
 * make impossible. `groupAndTagAll` used to hand back `PowerPoint.Shape`, whose
 * `id`/`left`/`top` are only populated by the `load` queued in the TAGGING
 * sync. When that sync failed — `InvalidParam passed to GetItem(id)`, the web
 * host refusing a stale proxy, which is a documented and CAUGHT outcome here —
 * the catch logged it and the function returned the proxy anyway. Every caller
 * then read `t.left` off a shape that had never loaded and threw
 * `PropertyNotLoaded` at `Shape.left`, out of a call whose charts were on the
 * slide and whose only real loss was re-editability.
 *
 * So a deck-wide rescale in PowerPoint on the web reported a crash for work
 * that had, on the slide, succeeded — and the same read is on the everyday
 * insert path, one sync away from the same fate.
 */
export interface TargetRef {
  id: string;
  left: number;
  top: number;
}

/** A tagged shape's position, or undefined when the host never answered for it. */
export function targetRef(shape: PowerPoint.Shape | undefined): TargetRef | undefined {
  if (!shape) return undefined;
  const id = loadedValue(() => shape.id);
  const left = loadedValue(() => shape.left);
  const top = loadedValue(() => shape.top);
  if (typeof id !== "string" || !id) return undefined;
  if (!Number.isFinite(left) || !Number.isFinite(top)) return undefined;
  return { id, left: left as number, top: top as number };
}
