/**
 * Reading what is selected on the slide: the selected chart, the insert point, and selected charts.
 */
import { rememberConfig } from "./prior-config";
import { say, sayCount } from "./said";
import { isLive, loadedItems, loadedValue, untrack } from "./office-proxy-read";
import { trace } from "../core/trace";
import { errorText } from "./office-error-text";
import type { Rect } from "../core/placement";
import { SELECTION_TIMEOUT_MS } from "./host-timing";
import { type EditTarget, targetRef } from "./render-types";
import { boundedRun } from "./host-deadline";
import { emptyBodyPlaceholders } from "./free-placeholders";
import {
  CHART_TAG,
  type ChartTags,
  configKeyOf,
  configPresent,
  configTagValue,
  DECK_SCAN_CONFIG_BUDGET,
  drawNonceOf,
  isGroupShape,
  noGroupField,
  isPlaceholderShape,
  nonceField,
  originOf,
  partIdsOf,
  readChartTagValues,
} from "./chart-tags";
import { getTargetSlide } from "./deck-slides";
import { ChartInUserGroup, SeveralChartsSelected } from "./several-charts";
import { chartsInsideUserGroups } from "./deck-scan";
import { supports } from "./host-support";

/**
 * The config tag's KEY of each selected shape, queued (presence only, never the text: see `configKeyOf`). A shape the
 * host gives no tags collection for (`tags` is undefined; seen on a real host beside a refused group) throws here,
 * synchronously, so it is said as what it is rather than as a "Cannot read properties of undefined" error.
 */
function selectedKeys(selected: PowerPoint.Shape[]): PowerPoint.Tag[] {
  let tags: PowerPoint.Tag[] | undefined;
  try {
    tags = selected.map((s) => configKeyOf(s));
  } catch (err) {
    trace("pane", "a selected shape would not give its tags", { error: errorText(err) });
  }
  if (!tags) {
    throw new Error(
      say(
        "Could not read the selected chart's settings: PowerPoint would not give the tags of a selected shape. Try again.",
      ),
    );
  }
  return tags;
}

/**
 * How many selected shapes the host would not say whether they carry a chart's settings for (`configPresent` undefined:
 * refused or never answered). Silence is not "no": such a shape may be a chart, so the read says it did not hear.
 */
function unansweredKeys(keys: PowerPoint.Tag[]): number {
  return keys.filter((k) => configPresent(k) === undefined).length;
}

/** The sentence for a selection read that was not answered for `n` of the selected shapes. */
function didNotAnswer(n: number): string {
  return sayCount(
    n,
    "Could not read the selected chart's settings: PowerPoint did not answer for 1 selected shape. Try again.",
    "Could not read the selected chart's settings: PowerPoint did not answer for {n} selected shapes. Try again.",
  );
}

/** What the selected-chart read says when the chart holds more tag text than one read takes. */
function tooLargeToRead(): string {
  return say(
    "The selected chart is too large to read: its settings and tags would pass {mb} MiB. Delete the chart and insert it again.",
    { mb: DECK_SCAN_CONFIG_BUDGET / (1024 * 1024) },
  );
}

/**
 * The deck's own id for a slide named by a SELECTION.
 *
 * office-js#2474 (reported on Windows desktop, closed `not planned`): a `SlideRange`'s `id` lacks the `#XYZ` suffix the
 * same slide carries in `presentation.slides`, so `slides.getItem(rangeId)` answers InvalidArgument where
 * `getItemAt(index)` works. Left alone, an update resolves that id with `getItemOrNullObject`, gets a null object, and
 * the chart is filtered out as "the slide is gone": Edit does nothing, with no error. On the web host the ids happen to
 * round-trip. So an id that is not in the deck's list is matched by prefix `rangeId#`. Pure.
 */
export function deckIdForSelectedSlide(rangeId: string | undefined, deckIds: string[]): string | undefined {
  if (!rangeId) return undefined;
  if (deckIds.includes(rangeId)) return rangeId;
  const withSuffix = deckIds.filter((id) => id.startsWith(`${rangeId}#`));
  // Exactly one, or nothing: guessing between two would put the edit on the wrong slide, worse than a silent no-op.
  return withSuffix.length === 1 ? withSuffix[0] : undefined;
}

/** What a selection read hands on: see `readSelectedCarriers`. */
interface SelectedCarriers {
  /** The deck's id for the selected slide, or undefined when the host would not name one. */
  slideId: string | undefined;
  /** The selected shapes that carry a config tag, in selection order. */
  carriers: PowerPoint.Shape[];
  /** How many selected shapes the host would not say whether they carry one for (`unansweredKeys`). */
  unanswered: number;
  /** The charts inside selected groups the person made, which nothing here reads: see `chartsInsideUserGroups`. */
  nested: { slide: number; title?: string }[];
  /** The selected shapes, past the placeholders (the caller may `untrack` them when it is done). */
  selected: PowerPoint.Shape[];
}

/**
 * The first two syncs of both selection reads: the selected slide's id, the deck's ids and the selected shapes, then
 * the config tag's KEY of every selected shape. Answers the slide's id, the shapes that carry a config, and how many
 * shapes the host would not answer for; the refusals that follow differ per caller and stay with it, as the deadline does.
 */
async function readSelectedCarriers(context: PowerPoint.RequestContext): Promise<SelectedCarriers> {
  const slides = context.presentation.getSelectedSlides();
  const slide = slides.getItemAt(0);
  slide.load("id");
  // The deck's ids too, in the sync this read already costs: every target built from this read is resolved BY ID on a
  // later edit, so the range's id must be normalised (`deckIdForSelectedSlide`, office-js#2474).
  const deck = context.presentation.slides;
  deck.load("items/id");
  const shapes = context.presentation.getSelectedShapes();
  shapes.load("items/id,items/left,items/top,items/type");
  await context.sync();

  // A shape-collection read answered with nothing means no selection to speak of: the same as "not an SSF chart"
  // (`loadedItems`). Past the placeholders, as every tag sweep is (`isPlaceholderShape`): a date placeholder rejects the
  // whole sync of a tag read addressed to it (measured), and Ctrl+A selects it with everything else.
  const selected = (loadedItems(shapes) ?? []).filter((x) => !isPlaceholderShape(x));
  // KEY FIRST, FOR EVERY SELECTED SHAPE, THEN THE TEXT OF THE ONE CHART: a tag value is transferred only for the one
  // shape that carries a config (none when there are several, refused by the caller), so Ctrl+A on a slide of hundreds
  // of shapes with huge configs transfers keys, and the chart is found wherever it sits. Config text is then read a
  // batch at a time, in order, and no more once the budget closes.
  const keys = selectedKeys(selected);
  await context.sync();
  const carriers = selected.filter((_, i) => configPresent(keys[i]) === true);
  let unanswered = unansweredKeys(keys);
  // Every chart group of ours carries the tag, so a group that answered "none" is the person's own.
  const groups = selected.filter((s, i) => configPresent(keys[i]) === false && isGroupShape(s));
  for (const k of keys) untrack(k);

  // The selected slide's id, matched against the deck's list rather than trusted. A host that will not name the slide
  // leaves no target (the pane says "not an SSF chart"); one that will not answer for the deck leaves the range's id.
  const rangeId = loadedValue(() => slide.id);
  const deckIds = (loadedItems(deck) ?? []).map((sl) => loadedValue(() => sl.id)).filter((id): id is string => !!id);
  const slideId = deckIds.length ? deckIdForSelectedSlide(rangeId, deckIds) : rangeId;
  if (rangeId && slideId !== rangeId)
    trace("pane", "the selected slide's id is not the deck's id for it", { rangeId, slideId: slideId ?? null });
  let nested: { slide: number; title?: string }[] = [];
  if (groups.length && supports("1.8")) {
    const at = deckIds.indexOf(slideId ?? "");
    const inside = await chartsInsideUserGroups(
      context,
      groups.map((shape) => ({ slide: at + 1, shape })),
      at,
      at + 1,
      { left: DECK_SCAN_CONFIG_BUDGET },
    );
    nested = inside.found;
    // A group that would not open may hold a chart: silence, as for a shape.
    unanswered += inside.blind;
  }
  return { slideId, carriers, unanswered, nested, selected };
}

/** A chart read back from a shape's tags: its config text and the edit target that addresses it. */
type ChartRead = { configJson: string; target: EditTarget };

/**
 * The chart one shape's tags describe, or null when they do not describe one the pane can edit (no usable config, or a
 * position the host would not answer for). `accepts` may refuse it after those two, by the shape's draw tag.
 *
 * Without a position it cannot be an edit target: every later update resolves it by id and re-renders at that corner.
 */
function chartFromTags(
  slideId: string,
  shape: PowerPoint.Shape,
  { config, parts, origin, draw }: ChartTags,
  accepts?: (draw: PowerPoint.Tag) => boolean,
): ChartRead | null {
  const configJson = configTagValue(config);
  const at = targetRef(shape);
  if (!configJson || !at) return null;
  if (accepts && !accepts(draw)) return null;
  rememberConfig(slideId, at.id, configJson);
  return {
    configJson,
    target: {
      slideId,
      shapeId: at.id,
      left: at.left,
      top: at.top,
      partIds: partIdsOf(parts, at.id),
      origin: originOf(origin),
      ...nonceField(draw),
      ...noGroupField(shape),
    },
  };
}

/**
 * Read the SSF Charts config back from the current selection (the tag written at insert time). Returns null when the
 * selection is not an SSF chart, throws `SeveralChartsSelected` when it holds more than one (the callers work on ONE
 * chart, and which of several is the person's to say), and `ChartInUserGroup` when the one sits in a group they made. Requires PowerPointApi 1.5 (getSelectedShapes).
 */
export async function loadChartFromSelection(
  // The selection budget by default, not the 90s readback one: callers call this bare, and a selection subsystem gone
  // quiet (office-js#7111, measured) would hold "Working…" for a minute and a half. Measured: answered reads took at
  // most 2,323ms.
  budgetMs: number = SELECTION_TIMEOUT_MS,
): Promise<ChartRead | null> {
  return boundedRun(
    "reading the selected chart",
    async (context) => {
      const { slideId, carriers, unanswered, nested } = await readSelectedCarriers(context);
      // No slide id, no target: nothing a value read could hand on, so none is asked.
      if (typeof slideId !== "string") return null;
      const charts = carriers.length + nested.length;
      if (charts > 1) throw new SeveralChartsSelected(charts);
      // A shape the host would not answer for may be the chart, or a second one beside the chart that did answer:
      // either way this did not hear what is selected, and says so rather than guess.
      if (unanswered > 0) throw new Error(didNotAnswer(unanswered));
      if (nested.length) throw new ChartInUserGroup();
      let found = null as ChartRead | null;
      const budget = { left: DECK_SCAN_CONFIG_BUDGET };
      const notRead = await readChartTagValues(
        carriers,
        () => context.sync(),
        (i, tags) => {
          const read = chartFromTags(slideId, carriers[i], tags);
          if (!read) return true;
          found = read;
          return false;
        },
        1,
        undefined,
        budget,
      );
      // The budget closed on a shape (all its tags were charged, not only its config) before a chart was found:
      // say so rather than answer "not a chart" for a shape that was never read.
      if (!found && notRead > 0) throw new Error(tooLargeToRead());
      return found;
    },
    budgetMs,
  );
}

/**
 * Whether the chart whose anchor is `target` now sits inside a group the person made on its slide, where no lookup by id
 * reaches it. "unknown" where the host would not say, or a group would not open: that is no proof the chart is gone.
 */
export async function heldChartInUserGroup(target: EditTarget): Promise<"held" | "not" | "unknown"> {
  if (!supports("1.8")) return "not";
  try {
    return await boundedRun(
      "looking for the chart inside your groups",
      (context) => lookInUserGroups(context, target),
      SELECTION_TIMEOUT_MS,
      true, // quiet: it only picks which sentence is said
    );
  } catch {
    return "unknown";
  }
}

async function lookInUserGroups(context: PowerPoint.RequestContext, target: EditTarget) {
  const slide = context.presentation.slides.getItemOrNullObject(target.slideId);
  slide.load("id");
  await context.sync();
  if (slide.isNullObject) return "not";
  const shapes = slide.shapes;
  shapes.load("items/id,items/type");
  await context.sync();
  const items = loadedItems(shapes);
  if (!items) return "unknown";
  // Only the person's own groups: every chart group of ours carries the tag.
  const all = items.filter(isGroupShape);
  const keys = selectedKeys(all);
  await context.sync();
  const groups = all.filter((_, i) => configPresent(keys[i]) === false).map((shape) => ({ slide: 0, shape }));
  const inside = await chartsInsideUserGroups(context, groups, 0, 1, { left: DECK_SCAN_CONFIG_BUDGET });
  if (inside.ids.includes(target.shapeId)) return "held";
  return inside.blind || unansweredKeys(keys) ? "unknown" : "not";
}

/**
 * The chart whose anchor is `target`, read by id AND draw nonce, with nothing selected: the config tag of that one shape.
 *
 * For an action on the chart the pane is editing when the selection holds nothing (right after an Update). An id alone is
 * not the chart: a shape can take a freed id, so the shape must hold the target's draw nonce (a target without one needs a
 * shape holding no draw tag at all, the same proof `ownAnchors` asks). Null when the shape is gone, is another chart,
 * carries no config, or the host would not answer.
 */
export async function loadChartFromTarget(
  target: EditTarget,
  budgetMs: number = SELECTION_TIMEOUT_MS,
): Promise<ChartRead | null> {
  return boundedRun(
    "reading the pane's chart by its id",
    async (context) => {
      const shape = context.presentation.slides
        .getItemOrNullObject(target.slideId)
        .shapes.getItemOrNullObject(target.shapeId);
      shape.load("id,left,top,type");
      await context.sync();
      if (!isLive(shape)) return null;
      let found = null as ChartRead | null;
      await readChartTagValues(
        [shape],
        () => context.sync(),
        (_i, tags) => {
          const read = chartFromTags(target.slideId, shape, tags, (draw) => {
            const held = drawNonceOf(draw);
            return !(target.nonce === undefined ? held !== null : held !== target.nonce);
          });
          if (!read) return true;
          found = read;
          return false;
        },
        1,
        undefined,
        { left: DECK_SCAN_CONFIG_BUDGET },
      );
      return found;
    },
    budgetMs,
  );
}

/** What the Insert's first read of the selection found: see `readInsertSelection`. */
export interface InsertSelection {
  /** The one plain shape's bounds, or null: nothing, a chart, a group holding one, several, or no answer. */
  bounds: { left: number; top: number; width: number; height: number } | null;
  /**
   * The read ANSWERED, inside its budget, with a loaded, empty list of shapes. False for every other outcome (silence, a
   * refusal, an unloaded collection, one shape, a chart, several shapes): only a positive "nothing is selected" lets the
   * Insert skip `dropShapeSelection`.
   */
  empty: boolean;
}

/**
 * The selection read the Insert starts with, and whether it can prove there is nothing to let go of.
 *
 * `dropShapeSelection` costs 760-876ms (measured) and has nothing to do when no shape is selected, so the Insert skips it
 * on `empty`, trusting only the host's own answer of an array of length zero. A decision, accepted by the owner: it cannot
 * rule out office-js#4222 (`getSelectedShapes()` "sometimes answers an EMPTY array while a shape is selected"), so on such
 * a host the skip leaves office-js#2775 (adding a text box deletes the selected shape) exposed for that one Insert.
 */
export async function readInsertSelection(): Promise<InsertSelection> {
  try {
    // Bounded, on the short selection budget: it is the FIRST host call the Insert button makes and `guard()` has no
    // deadline on `fn()`, so a quiet host would hang the whole insert. Its answer is optional (null means "no
    // placeholder to fit"), so giving up costs only that convenience.
    return await boundedRun(
      "reading the selection's bounds",
      async (context): Promise<InsertSelection> => {
        const shapes = context.presentation.getSelectedShapes();
        shapes.load("items/left,items/top,items/width,items/height,items/type");
        await context.sync();
        const items = loadedItems(shapes);
        if (!items) return { bounds: null, empty: false };
        if (items.length === 0) return { bounds: null, empty: true };
        if (items.length !== 1) return { bounds: null, empty: false };
        const s = items[0];
        const tag = s.tags.getItemOrNullObject(CHART_TAG);
        tag.load("value");
        await context.sync();
        if (configTagValue(tag)) return { bounds: null, empty: false }; // it's a chart — edit, don't cover
        // Nor a group of the person's own that holds a chart, or would not say whether it does.
        if (isGroupShape(s) && supports("1.8")) {
          const left = { left: DECK_SCAN_CONFIG_BUDGET };
          const inside = await chartsInsideUserGroups(context, [{ slide: 0, shape: s }], 0, 1, left);
          if (inside.found.length || inside.blind) return { bounds: null, empty: false };
        }
        return { bounds: { left: s.left, top: s.top, width: s.width, height: s.height }, empty: false };
      },
      SELECTION_TIMEOUT_MS,
      true, // quiet: optional; a late answer is not an error
    );
  } catch {
    return { bounds: null, empty: false };
  }
}

/**
 * The id of the slide the user is looking at, or null when the host would not say.
 *
 * Read only to tell whether the user is still where they were: it is compared with another read of the same kind, never
 * used to address a slide (office-js#2474), and a host that does not answer is "cannot tell", never "moved". Bounded and
 * quiet: the answer is optional.
 */
export async function readSelectedSlideId(): Promise<string | null> {
  try {
    return await boundedRun(
      "reading which slide is showing",
      async (context) => {
        const slide = context.presentation.getSelectedSlides().getItemAt(0);
        slide.load("id");
        await context.sync();
        const id = loadedValue(() => slide.id);
        return typeof id === "string" && id ? id : null;
      },
      SELECTION_TIMEOUT_MS,
      true,
    );
  } catch {
    return null;
  }
}

/**
 * The SSF charts in the current selection (for Same Scale on a subset), and how many were left out.
 *
 * `overBudget` counts the charts past `DECK_SCAN_CONFIG_BUDGET`, charged as the deck scan charges them
 * (`readChartTagValues`): they are not in `charts`, their config was never handed on and their parts list never
 * parsed. A caller that acts on "the charts in the selection" MUST refuse when it is not 0 rather than act on the
 * subset that fit, as `scanIsComplete` makes the deck scan's callers do.
 */
export async function listChartsInSelection(): Promise<{
  charts: ChartRead[];
  overBudget: number;
  nested: number;
}> {
  // On the selection budget, not the 90s readback default: Same Scale on a selection is a button a person waits on.
  return boundedRun(
    "reading the charts in the selection",
    async (context) => {
      const { slideId, carriers, unanswered, nested, selected } = await readSelectedCarriers(context);
      // No slide id, no target: no value is asked for a chart that could never be handed on.
      if (typeof slideId !== "string") return { charts: [], overBudget: 0, nested: 0 };
      // A shape the host would not answer for may be a chart, and Same Scale takes the union of ALL of them: refused
      // whole, as a selection past the budget is.
      if (unanswered > 0) throw new Error(didNotAnswer(unanswered));
      const budget = { left: DECK_SCAN_CONFIG_BUDGET };
      const charts: ChartRead[] = [];
      // The deck scan's running budget, in the same order: a chart that does not fit closes it, and it and every one
      // after it is counted, not asked for, not parsed (`partIdsOf`) and not handed on.
      const notAsked = await readChartTagValues(
        carriers,
        () => context.sync(),
        (i, tags) => {
          const read = chartFromTags(slideId, carriers[i], tags);
          if (read) charts.push(read);
          return true;
        },
        undefined,
        undefined,
        budget,
      );
      for (const s of selected) untrack(s);
      return { charts, overBudget: notAsked, nested: nested.length };
    },
    SELECTION_TIMEOUT_MS,
  );
}

/**
 * Every shape's rectangle on the slide the next insert would draw onto.
 *
 * What the placement rule needs, and nothing else.
 *
 * **`null` when the host would not answer, and never `[]`.** With nothing occupied, `placeBeside` succeeds on its first
 * pass and hands back the origin UNMOVED, so two inserts onto a slide the host will not describe would land on the same
 * point. "No shapes here" and "I could not look" must reach the caller as different answers. A real host refused every
 * shape read on a whole deck (measured), so this is ordinary behaviour, not a corner.
 *
 * An empty body or content placeholder comes back with `fillable: true`: the caller keeps it out of the obstacles and
 * may put the chart in it (see `emptyBodyPlaceholders`).
 */
export async function getSlideShapeBounds(slideId?: string): Promise<Rect[] | null> {
  try {
    // On the selection budget, not the readback one: this runs on the Insert click and its answer is optional.
    return await boundedRun(
      "reading what is already on the slide",
      async (context) => {
        const slide = getTargetSlide(context, slideId);
        slide.shapes.load("items/left,items/top,items/width,items/height,items/type,items/name");
        await context.sync();
        const items = loadedItems(slide.shapes);
        if (!items) return null;
        const free = await emptyBodyPlaceholders(context, items);
        return items
          .map((s) => ({
            left: s.left,
            top: s.top,
            width: s.width,
            height: s.height,
            ...(free.has(s) ? { fillable: true, fillKind: free.get(s) } : {}),
          }))
          .filter((r) => [r.left, r.top, r.width, r.height].every((n) => typeof n === "number" && Number.isFinite(n)));
      },
      SELECTION_TIMEOUT_MS,
      true, // quiet: optional; a late answer is not an error
    );
  } catch {
    return null;
  }
}
