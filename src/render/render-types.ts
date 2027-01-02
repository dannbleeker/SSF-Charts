import { loadedValue } from "./office-proxy-read";

export interface InsertOptions {
  /** Top-left of the chart frame on the slide, in points. */
  left?: number;
  top?: number;
  /**
   * Draw onto THIS slide instead of the selected one: a recovery after an in-place update deleted a chart and
   * failed to redraw it must go back to the chart's own slide. Falls back to the selected slide when the deck's
   * listing no longer holds the id. If the listing cannot be read the id is tried as given, and a slide that is
   * not there fails the draw rather than falling back.
   */
  slideId?: string;
  /**
   * Where on the SELECTED slide the chart goes when `slideId` turns out not to be in the deck: `left` and `top` were chosen for the
   * named one. Without it they are used there too.
   */
  placeOnSelected?: () => Promise<{ left: number; top: number }>;
  /** Fingerprint of the scene being drawn, written alongside the config tag. Absent means the chart's next update redraws. */
  sceneTag?: string;
  /** Group the shapes after insertion (default true). */
  group?: boolean;
  fontFamily?: string;
  /** Serialized chart model stored as a tag on the inserted group (PowerPointApi 1.3+), so the chart can be re-opened and re-edited. */
  tagData?: string;
  /** Accessible description set on the chart group (Shape.altTextDescription); comes from the scene's `desc` (see describeChart). */
  altText?: string;
  /** Accessible title (Shape.altTextTitle); comes from the chart title. */
  altTitle?: string;
  /**
   * Batch size for renderShapesChunked: the ceiling, and when given also the fixed start (no ramp from three).
   * Defaults to SHAPES_PER_SYNC (10) with a small first sync, the size following the measured time per shape
   * (`batch-pace.ts`). Measured: PowerPoint web stops answering when a batch is too big, on an off-screen slide
   * as well (40 never answered). No product path passes a different value; a test passes a smaller one.
   */
  shapesPerSync?: number;
  /**
   * A PNG of the WHOLE scene, base64: a bare payload, a `data:` URI, or the `image/png;base64,…` form without
   * scheme (`barePng` normalises all three; Office.js wants the bare payload).
   *
   * Used only when the host advertises PowerPointApi 1.8 (`ShapeFill.setImage`) and the payload is under
   * MAX_PICTURE_BASE64: the chart is then inserted as ONE picture shape. Otherwise it is ignored (`wantsPicture`).
   * It must be a raster of the same scene that sizes the box (`scene.width` x `scene.height` points), or the
   * chart is distorted. Never stored in ChartConfig or a shape tag.
   */
  pictureBase64?: string;
  /** The chart on the slide is a picture (Explode asked it): an update does not ask it for a group, which it would refuse. */
  ofPicture?: true;
}

/**
 * What an update (or an insert) left on the slide, as fields of the target it hands back. `UPDATE_LEFT_KEYS`
 * lists them and the compiler holds that list to this interface; every layer that carries the answer must carry
 * them all. Each is an answer (output only, like `EditTarget.size`: a target handed back in has it stripped)
 * except `looseShapes` and `looseUngrouped`, which the target keeps because the next update reads them
 * (`unlistedLoose`).
 */
export interface UpdateLeft {
  /**
   * An ungrouped chart whose list of parts could not be saved, though its config was: an Update will delete
   * only its anchor and leave the rest of the old chart, because Update never deletes a shape nobody listed.
   * Set by Insert (see `keepPartsListed`).
   */
  partsUnlisted?: true;
  /** `partsUnlisted` when the write of the list never got an answer (its sync timed out): it may have landed. Never set with `partsUnlisted`. */
  partsUnlistedUnknown?: true;
  /**
   * How many of this chart's shapes the host would not take into its group (the chart was grouped from the
   * subset the host named, a short id read): they sit loose beside the group and cannot be listed, so an Update
   * cannot take them (`leftBehind` says so). Set by Insert and by an Update's redraw; kept on the target the
   * caller hands back, EXCEPT when `looseUngrouped` is set: then no group held the chart and the count is only
   * the note for the operation that drew it.
   */
  looseShapes?: number;
  /**
   * `looseShapes` counts the shapes of a chart that ended up ungrouped (addGroup refused, the grouping sync
   * failed, no member handle), not the leftovers of a subset group. Those shapes are on the chart's parts list
   * (or the chart is `partsUnlisted`), so a later Update deletes them with the list and must not read
   * `looseShapes` as shapes nothing deleted; `unlistedLoose` is the one reader that honours it.
   *
   * The count leaves out the chart's anchor (the shape that carries its settings). When the settings were
   * refused too (`lost`), the anchor is one more loose shape: the notes count it from `lost`
   * (`looseAsCounted`), and the target is not changed, so a target handed back in is never counted twice.
   */
  looseUngrouped?: true;
  /**
   * How many other shapes the chart an Update just redrew had, when it was ungrouped and carried no parts list,
   * so only its anchor could be removed. An estimate from the chart's own config; absent when nothing was left.
   */
  leftBehind?: number;
  /**
   * How many shapes of the old chart a redraw left on the slide, counted from the slide: the shapes its parts
   * list named that it could not prove its own (a short or hollow read withholds the proof) and found still
   * there, plus the old group's loose shapes (`looseShapes` on the target it was handed). Absent when nothing was left.
   */
  leftKept?: number;
  /** Shapes were left but the count could not be bounded or believed (a hostile or huge config): said without a number. */
  leftBehindUnknown?: true;
  /**
   * The listing behind the redraw's delete was not the whole slide, so whether the old chart was removed is not
   * known. Set with `leftBehindUnknown` and in place of the numbers that assume the delete worked (`leftBehind`,
   * and the part of `leftKept` counted off the listing). Set with `oldNotRemoved` when the listing named some
   * old shapes without being proven whole: that count is then a minimum.
   */
  oldUnconfirmed?: true;
  /**
   * How many of the shapes an Update deleted were still on the slide when the redraw landed: `Shape.delete` is
   * silent, so the host can take it without doing it (measured). Read off a listing queued with the redraw's
   * first sync. Absent when they are gone or the listing was not answered; nothing extra is deleted.
   */
  oldNotRemoved?: number;
  /**
   * How many shapes the host's refused picture left on the slide: the rectangle it created and would not name,
   * whose cleanup delete was ignored. Counted off a listing proven whole against the slide before the picture.
   * Absent when none stayed.
   */
  pictureLeft?: number;
  /**
   * How many shapes of a second copy of the new chart stay on the slide: the first draw was answered, listed as
   * missing, drawn again, and then showed up late beside the repair. This counts what could not be removed.
   */
  secondCopy?: number;
  /** `secondCopy` when the last look at the slide was not answered: a second copy may stand there. OUTPUT ONLY. */
  secondCopyUnknown?: true;
  /** `pictureLeft` when no listing proven whole could say: the refused picture's rectangle may still be on the slide. OUTPUT ONLY. */
  pictureLeftUnknown?: true;
  /** 1 when the redraw was handed a picture and the host refused it (or took none), so the chart was drawn as shapes; summed over charts. OUTPUT ONLY. */
  pictureRefused?: number;
  /** Shapes of the new chart that PowerPoint's own list of the slide does not show (a draw it answered and never kept). OUTPUT ONLY. */
  missingShapes?: number;
}

/**
 * Every field of `UpdateLeft`, as a record the compiler holds to the interface: a field missing here (or extra) is a type error.
 * "answer": what the update said, which a target handed back in must not echo. "kept": stays on the target for the next update.
 */
export const UPDATE_LEFT_KEYS: Record<keyof UpdateLeft, "answer" | "kept"> = {
  partsUnlisted: "answer",
  partsUnlistedUnknown: "answer",
  looseShapes: "kept",
  missingShapes: "answer",
  looseUngrouped: "kept",
  leftBehind: "answer",
  leftKept: "answer",
  leftBehindUnknown: "answer",
  oldUnconfirmed: "answer",
  oldNotRemoved: "answer",
  pictureLeft: "answer",
  secondCopy: "answer",
  secondCopyUnknown: "answer",
  pictureLeftUnknown: "answer",
  pictureRefused: "answer",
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

/** Where an existing SSF chart lives on the deck, for in-place update. */
export interface EditTarget extends UpdateLeft {
  slideId: string;
  shapeId: string;
  left: number;
  top: number;
  /** The rest of the chart's shapes when it is ungrouped, read back from the parts tag (CHART_PARTS_TAG), so an in-place update deletes the whole chart. */
  partIds?: string[];
  /**
   * The anchor was read and is no group. A shape's kind never changes under one id (grouping makes a new shape), so an update need
   * not ask it for members: PowerPoint refuses the whole sync that asks a shape that is no group for its group.
   */
  anchorIsNoGroup?: true;
  /**
   * The draw nonce the chart's anchor held when this target was read or written (`CHART_DRAW_TAG`): new for
   * every anchor, so it tells a shape that still is this chart's anchor from another chart that took the id
   * after the anchor was deleted (a paste, a Ctrl+D copy). `ownAnchors` requires the shape's own to equal it.
   * Absent for a chart whose nonce was never written or read (an older build's chart, a scan that refused an
   * over-long value): the proof is then the config tag's presence and the shape holding no draw tag. A shape
   * with no nonce under a target that has one is not that anchor. A repair by the settle pass writes the nonce
   * with the config and hands it back in the target.
   */
  nonce?: string;
  /** The frame origin the chart was drawn at (CHART_ORIGIN_TAG), so an in-place update lands where the chart already is. Absent on older charts. */
  origin?: {
    left: number;
    top: number;
    anchorLeft: number;
    anchorTop: number;
    /** Read off the chart's corner (`withTrueAnchor`): the slide holds no such tag yet. */
    unwritten?: true;
  };
  /**
   * Why this target cannot be used to edit the chart again; absent when it can. The chart is on the slide in both cases.
   *
   * - `"no-config"`: the shapes landed but `POWERCHART_CONFIG` did not, so clicking the chart says it is not an
   *   SSF chart and reopening the deck loses the config.
   * - `"unknown-shape"`: the chart was redrawn and the host would not say where. `shapeId` names the shape this
   *   same call already deleted, so it must not be kept (the next update would resolve a dead id or a group
   *   member and draw a second chart over the rest): the target is spent.
   *
   * A reason, not a boolean, because the pane words them differently: "not editable" versus "lost track of it".
   */
  lost?: "no-config" | "unknown-shape";
  /**
   * The size the chart was redrawn at when that is not the size the caller's scene was built at; absent on
   * every other update. It is the person's own resize, kept (`keepResizedSize` wrote it into the config tag),
   * and the caller's config still names the drawn size, so this is how the caller learns it; the pane takes it
   * over as its width and height. OUTPUT ONLY: a target handed back in has it stripped.
   */
  size?: { width: number; height: number };
}

/** What an update that returned `null` says about why, beyond "gone": see `UpdatedTargets.unconfirmed` and `.settingsGone`. */
export interface UpdateAnswer {
  unconfirmed?: boolean;
  settingsGone?: boolean;
  /** Nothing was done to the chart (a Stop came before its turn): the target handed back is the one it went in with, not a redraw. */
  untouched?: boolean;
}

/**
 * What `updateChartsInSlides` answers: the targets of the charts it resolved. A chart whose slide or shape the
 * host would not resolve is dropped from the list, so it cannot be paired with the charts asked by position;
 * `perItem` can.
 *
 * `perItem` is one entry per chart asked, in the order asked:
 *
 * - a target: the chart was written (redrawn or updated in place). It is the entry the list carries, `lost` and
 *   all, so a chart whose old shapes PowerPoint was asked to delete, and that failed after that, answers with its spent target
 *   (`unknown-shape`), not `null`.
 * - `null`: the call never touched it (the host would not resolve its slide or shape, a Stop came before it, or
 *   a redraw failed, which leaves the old chart alone). The target the caller passed in is still the truth.
 *
 * A non-enumerable property on the list, so a comparison, a spread or `JSON.stringify` still sees the plain list.
 */
export type UpdatedTargets = EditTarget[] & {
  readonly perItem: readonly (EditTarget | null)[];
  /**
   * Positions (in what was asked) of charts the update could not confirm: the host would not say whether the
   * shape under the remembered id is still the chart (a refused read, a failed confirmation sync). Not gone:
   * nothing was drawn, deleted or written, and `perItem` is `null`. Never set for a shape that answered as
   * another (a deleted chart, or one whose id another shape took): that is gone.
   */
  readonly unconfirmed: readonly number[];
  /**
   * Positions of charts whose remembered shape is there but answered that it holds no chart settings (the
   * settings tag write was refused, or another shape took the id). Nothing was done and `perItem` is `null`;
   * the pane says to check the slide before inserting the chart again.
   */
  readonly settingsGone: readonly number[];
};

/**
 * Where an insert has got to. A host that stops answering does not throw (the sync promise never settles), so
 * the phase is how the pane says where a stall happened.
 */
export type InsertPhase = "context" | "queue" | "commit" | "group" | "done";

/**
 * A slide reference that is re-acquired on every call, never held. `slides.getItemAt(i)` is positional until
 * the host resolves it; then Office.js rewrites its path to `getItem(id)`. For a slide just `add()`ed,
 * PowerPoint on the web returns an id that does not round-trip through `getItem`, so every later use of that
 * proxy throws "InvalidParam passed to GetItem(id)" (code 5010). A brand-new `getItemAt(i)` proxy has not
 * been resolved and executes cleanly, so call the thunk again for each sync batch. Pre-existing slides do not
 * hit this.
 *
 * A position is a promise about the deck, and the deck changes while a chart is drawn: a slide added, moved or deleted ahead of the
 * chart's puts another slide there. So a thunk for a slide the caller NAMED carries `prove`, which every sync that draws or groups is
 * preceded by (`followSlide`), and `slideName`, the id the deck lists that slide under now. It is asked for whenever the name is
 * needed: a copy of the id the caller gave goes stale when the host renames the slide.
 */
export type SlideThunk = (() => PowerPoint.Slide) & {
  prove?: (listing?: () => Promise<(string | undefined)[] | undefined>) => Promise<void>;
  slideName?: () => string;
};

/**
 * Where a chart's tagged shape ended up: plain values read off the proxy while it was readable, never the
 * proxy itself. A proxy's `id`/`left`/`top` are populated only by the `load` queued in the tagging sync; when
 * that sync failed (the web host refusing a stale proxy with `GetItem(id)`), a caller reading them threw
 * `PropertyNotLoaded` for a chart that was on the slide.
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
