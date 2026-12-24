/**
 * Reading what is selected on the slide: the selected chart, the insert point, and selected charts.
 */
import { rememberConfig } from "./prior-config";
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
  configKeyOf,
  configPresent,
  configTagValue,
  DECK_SCAN_CONFIG_BUDGET,
  drawNonceOf,
  isPlaceholderShape,
  nonceField,
  originOf,
  partIdsOf,
  readChartTagValues,
} from "./chart-tags";
import { getTargetSlide } from "./deck-slides";
import { SeveralChartsSelected } from "./several-charts";

/**
 * The config tag's KEY of each selected shape, queued (presence only, never the text: see `configKeyOf`); a shape the
 * host gives no tags collection for (`tags` is undefined, seen on a real host beside a refused group) throws here,
 * synchronously. That reaches the pane as "Cannot read properties of undefined (reading 'getItemOrNullObject')", which
 * names no cause and no remedy: it is said as what it is.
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
      "Could not read the selected chart's settings: PowerPoint would not give the tags of a selected shape. Try again.",
    );
  }
  return tags;
}

/**
 * How many selected shapes the host would not say whether they carry a chart's settings for (`configPresent` undefined:
 * the key read was refused, or never answered). Silence is not "no": such a shape may be a chart, so the read says it did
 * not hear, and neither calls the selection "not a chart" nor takes the one chart it did hear from for the only one.
 */
function unansweredKeys(keys: PowerPoint.Tag[]): number {
  return keys.filter((k) => configPresent(k) === undefined).length;
}

/** The sentence for a selection read that was not answered for `n` of the selected shapes. */
function didNotAnswer(n: number): string {
  return `Could not read the selected chart's settings: PowerPoint did not answer for ${n} selected ${n === 1 ? "shape" : "shapes"}. Try again.`;
}

/** What the selected-chart read says when the chart holds more tag text than one read takes. */
function tooLargeToRead(): string {
  return (
    `The selected chart is too large to read: its settings and tags would pass ${DECK_SCAN_CONFIG_BUDGET / (1024 * 1024)} MiB. ` +
    "Fix the shape's tags and try again."
  );
}

/**
 * The deck's own id for a slide named by a SELECTION.
 *
 * office-js#2474: a `SlideRange`'s `id` is not roundtrippable — it lacks the
 * `#XYZ` suffix the same slide carries when read from `presentation.slides`, so
 * `slides.getItem(rangeId)` answers InvalidArgument where `getItemAt(index)`
 * works. Reported on Windows desktop, closed `not planned`, and this repo hands
 * exactly such an id back as an EditTarget's `slideId` from
 * `loadChartFromSelection` — the pane's most-used read.
 *
 * The failure it produces is the silent kind. An update resolves that id with
 * `getItemOrNullObject`, gets a null object, and the chart is filtered out as
 * "the slide is gone, nothing to do": the user clicks their chart, edits it,
 * and nothing happens, with no error anywhere. On this web host the ids happen
 * to round-trip today — `edit the chart the user selected` has passed every
 * round — which is precisely why this must not be left to luck on a host
 * nobody here has run.
 *
 * The repair is the issue's own observation turned into a rule: the deck's id
 * is the range's id plus a `#suffix`, so an id that is not in the deck's list
 * is matched by that prefix. Pure, because the alternative is discovering on
 * someone's desktop that Edit does nothing.
 */
export function deckIdForSelectedSlide(rangeId: string | undefined, deckIds: string[]): string | undefined {
  if (!rangeId) return undefined;
  if (deckIds.includes(rangeId)) return rangeId;
  const withSuffix = deckIds.filter((id) => id.startsWith(`${rangeId}#`));
  // Exactly one, or nothing. Two slides answering to one prefix means the
  // assumption behind this whole repair is wrong on that host, and guessing
  // between them would put the user's edit on the wrong slide — which is worse
  // than the silent no-op this exists to prevent.
  return withSuffix.length === 1 ? withSuffix[0] : undefined;
}

/**
 * Read the SSF Charts config back from the current selection (the tag written
 * at insert time). Returns null when the selection is not an SSF chart, and throws
 * `SeveralChartsSelected` when it holds more than one: the callers work on ONE chart,
 * and which of several is the person's to say.
 * Requires PowerPointApi 1.5 (getSelectedShapes).
 */
export async function loadChartFromSelection(
  // THE SELECTION BUDGET BY DEFAULT. Without one this was the 90s readback
  // budget, and Edit selected chart, the banner's Edit it and Explode all call
  // it bare: a selection subsystem gone quiet (office-js#7111, eight times in
  // eight on 2026-12-15) held "Working…" for a minute and a half. The banner
  // already makes this same read on four seconds, and the archive's 57
  // answered "reading the selected chart" calls took at most 2,323ms.
  budgetMs: number = SELECTION_TIMEOUT_MS,
): Promise<{ configJson: string; target: EditTarget } | null> {
  return boundedRun(
    "reading the selected chart",
    async (context) => {
      const slides = context.presentation.getSelectedSlides();
      const slide = slides.getItemAt(0);
      slide.load("id");
      // The DECK's ids too, in the sync this read already costs. A SlideRange's
      // id is not roundtrippable (office-js#2474) and the target built below is
      // resolved by id on every later edit — see `deckIdForSelectedSlide`.
      const deck = context.presentation.slides;
      deck.load("items/id");
      const shapes = context.presentation.getSelectedShapes();
      shapes.load("items/id,items/left,items/top,items/type");
      await context.sync();

      // The host may answer a shape-collection read with nothing at all; then
      // there is no selection to speak of, which is the same answer as "the
      // selection is not an SSF chart". See `loadedItems`.
      //
      // Past the placeholders, as every tag sweep is (`isPlaceholderShape`): a
      // date placeholder rejects the whole sync of a tag read addressed to it,
      // and Ctrl+A selects it with everything else.
      const selected = (loadedItems(shapes) ?? []).filter((x) => !isPlaceholderShape(x));
      // KEY FIRST, FOR EVERY SELECTED SHAPE, THEN THE TEXT OF THE ONE CHART. A tag value is transferred for the only
      // shape that carries a config, and for none when there are several (refused below) or none at all: Ctrl+A on a
      // slide of hundreds of shapes with 31 MiB configs transfers keys, and the chart is found wherever it sits in the
      // order. It used to ask the first 8 shapes only, and a chart past them was not found: Edit, Explode and the
      // banner did nothing after Ctrl+A.
      const keys = selectedKeys(selected);
      await context.sync();
      const carriers = selected.filter((_, i) => configPresent(keys[i]) === true);
      const unanswered = unansweredKeys(keys);
      for (const k of keys) untrack(k);

      // The selected slide's id, once, matched against the deck's own list rather than trusted: a host that
      // will not name the slide leaves no target to hand back (the pane's "not an SSF chart" answer, survivable,
      // rather than a throw out of its most-used read), and one that will not answer for the deck leaves the
      // range's id as the only thing there is.
      const rangeId = loadedValue(() => slide.id);
      const deckIds = (loadedItems(deck) ?? [])
        .map((sl) => loadedValue(() => sl.id))
        .filter((id): id is string => !!id);
      const slideId = deckIds.length ? deckIdForSelectedSlide(rangeId, deckIds) : rangeId;
      if (rangeId && slideId !== rangeId)
        trace("pane", "the selected slide's id is not the deck's id for it", { rangeId, slideId: slideId ?? null });
      // No slide id, no target: nothing a value read could hand on, so none is asked (30 charts were 30 syncs).
      if (typeof slideId !== "string") return null;
      if (carriers.length > 1) throw new SeveralChartsSelected(carriers.length);
      // A shape the host would not answer for may be the chart, or a second one beside the chart that did answer:
      // either way this did not hear what is selected, and says so rather than guess.
      if (unanswered > 0) throw new Error(didNotAnswer(unanswered));
      let found = null as { configJson: string; target: EditTarget } | null;
      const budget = { left: DECK_SCAN_CONFIG_BUDGET };
      const notRead = await readChartTagValues(
        carriers,
        () => context.sync(),
        (i, { config, parts, origin, draw }) => {
          const configJson = configTagValue(config);
          const at = targetRef(carriers[i]);
          if (!configJson || !at) return true;
          rememberConfig(slideId, at.id, configJson);
          found = {
            configJson,
            target: {
              slideId,
              shapeId: at.id,
              left: at.left,
              top: at.top,
              partIds: partIdsOf(parts, at.id),
              origin: originOf(origin),
              ...nonceField(draw),
            },
          };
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
 * The chart whose anchor is `target`, read by id AND draw nonce, with nothing selected: the config tag of that one shape.
 *
 * For an action that works on the chart the pane is editing when the selection holds nothing (right after an Update nothing is
 * selected, though the pane holds the chart). An id alone is not the chart: a shape can take a freed id, so the shape must hold the
 * target's draw nonce (a target without one needs a shape holding no draw tag at all, the same proof `ownAnchors` asks). Null when
 * the shape is gone, is another chart, carries no config, or the host would not answer.
 */
export async function loadChartFromTarget(
  target: EditTarget,
  budgetMs: number = SELECTION_TIMEOUT_MS,
): Promise<{ configJson: string; target: EditTarget } | null> {
  return boundedRun(
    "reading the pane's chart by its id",
    async (context) => {
      const shape = context.presentation.slides
        .getItemOrNullObject(target.slideId)
        .shapes.getItemOrNullObject(target.shapeId);
      shape.load("id,left,top,type");
      await context.sync();
      if (!isLive(shape)) return null;
      let found = null as { configJson: string; target: EditTarget } | null;
      await readChartTagValues(
        [shape],
        () => context.sync(),
        (_i, { config, parts, origin, draw }) => {
          const configJson = configTagValue(config);
          const at = targetRef(shape);
          if (!configJson || !at) return true;
          const held = drawNonceOf(draw);
          if (target.nonce === undefined ? held !== null : held !== target.nonce) return true;
          rememberConfig(target.slideId, at.id, configJson);
          found = {
            configJson,
            target: {
              slideId: target.slideId,
              shapeId: at.id,
              left: at.left,
              top: at.top,
              partIds: partIdsOf(parts, at.id),
              origin: originOf(origin),
              ...nonceField(draw),
            },
          };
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
  /** The one plain shape's bounds, or null: nothing, a chart, several, or no answer. */
  bounds: { left: number; top: number; width: number; height: number } | null;
  /**
   * The read ANSWERED, inside its budget, with a loaded, empty list of shapes.
   * False for every other outcome, and in particular for silence, a refusal, a
   * collection that never loaded, one shape, a chart and several shapes: only
   * a positive "nothing is selected" lets the Insert skip `dropShapeSelection`.
   */
  empty: boolean;
}

/**
 * The selection read the Insert starts with, and whether it can prove there is
 * nothing to let go of.
 *
 * `dropShapeSelection` costs 760-876ms (a read of which slide is showing, then
 * a slide move) and has nothing to do when no shape is selected, so the Insert
 * skips it on `empty`. What that trusts: the host's own answer to this read, as
 * an array of length zero. It does NOT trust a missing answer, which is why a
 * timeout, an error or an unloaded collection are `empty: false` and still take
 * the drop. What it cannot rule out is office-js#4222: `getSelectedShapes()`
 * "sometimes answers an EMPTY array while a shape is selected", web and
 * desktop, closed COMPLETED. Nothing here can tell that answer from a true
 * empty one, and no host round has been run to see whether it still happens,
 * so on such a host the skip leaves office-js#2775 (adding a text box deletes
 * the selected shape) exposed for that one Insert. The owner accepted that
 * on 2026-12-18.
 */
export async function readInsertSelection(): Promise<InsertSelection> {
  try {
    // Bounded, and on the short selection budget. This was the only selection
    // read in the file not on `boundedRun`, and it is the FIRST host call the
    // Insert button makes — so a host that went quiet on it took the whole
    // insert with it: buttons disabled, "Working…" counting up forever, nothing
    // drawn and nothing said, and `guard()` has no deadline on `fn()` either.
    // Its answer is already optional (null means "no placeholder to fit"), so
    // giving up costs nothing but the placeholder convenience.
    return await boundedRun(
      "reading the selection's bounds",
      async (context): Promise<InsertSelection> => {
        const shapes = context.presentation.getSelectedShapes();
        shapes.load("items/left,items/top,items/width,items/height");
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
        return { bounds: { left: s.left, top: s.top, width: s.width, height: s.height }, empty: false };
      },
      SELECTION_TIMEOUT_MS,
      true, // quiet: optional, as above; a late answer is not an error
    );
  } catch {
    return { bounds: null, empty: false };
  }
}

/**
 * The id of the slide the user is looking at, or null when the host would not say.
 *
 * Read for one purpose: to tell whether the user is still where they were. The id is compared with another read of the
 * same kind (a selected slide's id carries a `#suffix` that is not the deck's, office-js#2474, so it is never used to
 * address a slide), and a host that does not answer is "cannot tell", never "moved". Bounded and quiet like the selection
 * reads beside it: the answer is optional.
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
 * Bounds of the currently selected shape when it is NOT an SSF chart —
 * used to insert a new chart into a selected placeholder/frame.
 */
export async function getSelectionBounds(): Promise<InsertSelection["bounds"]> {
  return (await readInsertSelection()).bounds;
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
  charts: { configJson: string; target: EditTarget }[];
  overBudget: number;
}> {
  // On the selection budget, not the 90s readback default it had: Same Scale
  // on a selection is a button a person waits on. The same first two syncs as
  // `loadChartFromSelection`'s (shapes, then keys), then a sync per batch of charts.
  return boundedRun(
    "reading the charts in the selection",
    async (context) => {
      const slide = context.presentation.getSelectedSlides().getItemAt(0);
      slide.load("id");
      /**
       * THE DECK'S IDS TOO — the same three lines `loadChartFromSelection`
       * carries, and this was the call site that never got them.
       *
       * A SlideRange's id is not roundtrippable (office-js#2474): the deck's id
       * is the range's id plus a `#suffix`, and `slides.getItem(rangeId)` answers
       * InvalidArgument where `getItemAt(index)` works. Every target built below
       * is resolved BY ID on a later edit, so an un-normalised id produces the
       * silent failure `deckIdForSelectedSlide` documents — the update resolves
       * it with `getItemOrNullObject`, gets a null object, and the chart is
       * filtered out as "the slide is gone, nothing to do". The user clicks their
       * chart, edits it, and nothing happens, with no error anywhere.
       *
       * The ids happen to round-trip on this web host today, which is precisely
       * why it must not be left to luck on a host nobody here has run. Rides the
       * sync this read already costs.
       */
      const deck = context.presentation.slides;
      deck.load("items/id");
      const shapes = context.presentation.getSelectedShapes();
      shapes.load("items/id,items/left,items/top,items/type");
      await context.sync();
      // Past the placeholders, as `loadChartFromSelection` reads them.
      const selected = (loadedItems(shapes) ?? []).filter((x) => !isPlaceholderShape(x));
      // KEY FIRST, as `loadChartFromSelection` reads it: the text of a config is transferred for the shapes that
      // carry one, a batch at a time and in order, and no more once the budget closes. The charge used to come
      // AFTER every shape's config, parts and origin had been transferred, so a selection of 32 MiB tags moved
      // all of them to refuse at the second.
      const keys = selectedKeys(selected);
      await context.sync();
      const carriers = selected.filter((_, i) => configPresent(keys[i]) === true);
      const unanswered = unansweredKeys(keys);
      for (const k of keys) untrack(k);
      // The selected slide's id, once, matched against the deck's own list rather than trusted: a host that
      // will not name the slide leaves no target to hand back (the pane's "not an SSF chart" answer, survivable,
      // rather than a throw out of its most-used read), and one that will not answer for the deck leaves the
      // range's id as the only thing there is.
      const rangeId = loadedValue(() => slide.id);
      const deckIds = (loadedItems(deck) ?? [])
        .map((sl) => loadedValue(() => sl.id))
        .filter((id): id is string => !!id);
      const slideId = deckIds.length ? deckIdForSelectedSlide(rangeId, deckIds) : rangeId;
      if (rangeId && slideId !== rangeId)
        trace("pane", "the selected slide's id is not the deck's id for it", { rangeId, slideId: slideId ?? null });
      // No slide id, no target: no value is asked for a chart that could never be handed on.
      if (typeof slideId !== "string") return { charts: [], overBudget: 0 };
      // A selection that holds a shape the host would not answer for is not read as the charts that did answer: the
      // caller acts on "the charts in the selection" (Same Scale takes the union of ALL of them), and one it never heard
      // from may be a chart. Refused whole, as a selection past the budget is.
      if (unanswered > 0) throw new Error(didNotAnswer(unanswered));
      const budget = { left: DECK_SCAN_CONFIG_BUDGET };
      const charts: { configJson: string; target: EditTarget }[] = [];
      // THE SAME RUNNING BUDGET AS THE DECK SCAN's, in the same order: a chart that does not fit closes it, and
      // it and every one after it is counted, not asked for, not parsed (`partIdsOf`) and not handed on.
      const notAsked = await readChartTagValues(
        carriers,
        () => context.sync(),
        (i, { config, parts, origin, draw }) => {
          const configJson = configTagValue(config);
          const at = targetRef(carriers[i]);
          // A shape whose position the host would not answer for cannot become an edit target: every later update
          // resolves it by id and re-renders at that corner. Dropping it reports one chart fewer; keeping it would
          // report a chart that cannot be edited.
          if (!configJson || !at) return true;
          rememberConfig(slideId, at.id, configJson);
          charts.push({
            configJson,
            target: {
              slideId,
              shapeId: at.id,
              left: at.left,
              top: at.top,
              partIds: partIdsOf(parts, at.id),
              origin: originOf(origin),
              ...nonceField(draw),
            },
          });
          return true;
        },
        undefined,
        undefined,
        budget,
      );
      for (const s of selected) untrack(s);
      return { charts, overBudget: notAsked };
    },
    SELECTION_TIMEOUT_MS,
  );
}

/**
 * Every shape's rectangle on the slide the next insert would draw onto.
 *
 * What the placement rule needs, and nothing else: the insert path had no idea
 * what was already on the slide, so its only answer to "where does this chart
 * go" was a fixed 14pt cascade that stacked charts on top of each other.
 *
 * **`null` when the host would not answer, and never `[]`.** This used to
 * return an empty array on any refusal, with a comment claiming placement then
 * "falls back to the cascade, which is what it always did". That sentence was
 * false, and the failure it hid is the exact pile the placement rule exists to
 * prevent: with nothing occupied, `placeBeside` succeeds on its first pass and
 * hands back the origin UNMOVED, so the caller's cascade is unreachable. Two
 * inserts onto a slide the host will not describe therefore land on precisely
 * the same point, one on top of the other — worse than the fixed cascade it
 * replaced. A real host refused every shape read on a whole deck
 * (`unread=8 slides=8`), so this is its ordinary behaviour, not a corner.
 *
 * "No shapes here" and "I could not look" have to reach the caller as different
 * answers, because only the second one means "do not trust the geometry".
 *
 * An empty body or content placeholder comes back with `fillable: true`: the caller keeps it out of
 * the obstacles and may put the chart in it (see `emptyBodyPlaceholders`).
 */
export async function getSlideShapeBounds(slideId?: string): Promise<Rect[] | null> {
  try {
    // On the selection budget, not the readback one: this runs on the Insert
    // click, its answer is optional, and a host that will not give it should
    // cost four seconds and a cascade rather than ninety and a dead button.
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
      true, // quiet: optional, as above; a late answer is not an error
    );
  } catch {
    return null;
  }
}
