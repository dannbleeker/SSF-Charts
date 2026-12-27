/**
 * Reading the deck back: which slides hold charts of ours, and what each one says.
 */
import { rememberConfig } from "./prior-config";
import { trace } from "../core/trace";
import { clipDeckText } from "../core/deck-text";
import { loadedItems, loadedValue, untrack } from "./office-proxy-read";
import { errorText } from "./office-error-text";
import { type EditTarget, targetRef } from "./render-types";
import { ppRun, step, syncsSoFar } from "./host-run";
import { withTimeout } from "./host-deadline";
import { READBACK_PAGE, READBACK_TIMEOUT_MS } from "./host-timing";
import {
  DECK_SCAN_CONFIG_BUDGET,
  configKeyOf,
  configPresent,
  configTagValue,
  configValueOf,
  isGroupShape,
  isPlaceholderShape,
  nonceField,
  originOf,
  partIdsOf,
  readChartTagValues,
} from "./chart-tags";
import { supports } from "./host-support";
import { slideCount } from "./deck-slides";
import { pushAll } from "../core/agg";

/**
 * What a deck-wide chart scan found, AND what it could not see.
 *
 * The second half is the point. `readChartsPage` has always been careful to
 * separate "no charts on this slide" from "this slide told us nothing" — and
 * then the count went to a trace and the function handed back a bare array. The
 * trace is off by default, so in ordinary use that distinction reached nobody:
 * Same Scale took its min and max from whatever answered and reported success
 * over a deck that provably did not share one scale, and the self-test's
 * "nothing was left behind" assertion could not fail once the scan went blind.
 * A real host produced both — `unread=8 slides=8`, then `unread=7 slides=8`.
 *
 * Three ways a scan can be short, kept apart because they are found by
 * different reads and a caller may care about only one:
 *
 * - `unread`  — the slide would not describe itself at all.
 * - `short`   — the slide's shape collection came back with fewer shapes than
 *               the slide's own count. Observed: `shapesExpected=19 shapesSeen=15`.
 * - `tagsUnread` — a shape's config tag would not answer either way, so
 *               "not a chart" and "could not tell" were the same answer.
 */
export interface DeckScan {
  charts: { configJson: string; target: EditTarget }[];
  /** Slides the host would not describe at all. */
  unread: number;
  /** Slides whose shape collection answered SHORT of the slide's own count. */
  short: number;
  /** Shapes whose config tag the host would not answer either way. */
  tagsUnread: number;
  /** Slides in the deck, so a caller can say "7 of 8" rather than "7". */
  slides: number;
  /** The host never answered how many slides the deck has: nothing was read, and an empty scan says nothing of the deck. */
  countUnknown?: true;
  /**
   * Charts that sit INSIDE a group the user made, one entry per chart: its
   * 1-based slide number and the title its stored config carries.
   *
   * A slide lists only its top-level shapes, and grouping a chart with a caption
   * or a logo (Ctrl+G, and the natural thing to do with a pile of loose shapes)
   * makes the tagged shape a MEMBER of a group the user owns. The top-level read
   * then answers "no tag" for that group and the chart is simply not in
   * `charts` — with `unread`, `short` and `tagsUnread` all still zero, because
   * the host answered everything it was asked. This is the fourth way a scan is
   * short, and the only one the host cannot be blamed for.
   *
   * It is a count of what could not be INCLUDED, not of what could not be read:
   * the update path resolves a chart by its shape id off the slide, and a
   * grouped child cannot be reached that way, so finding these is a reason to
   * refuse rather than a way to rescale them.
   */
  nested: { slide: number; title?: string }[];
  /**
   * Charts left out because holding their config text would pass `DECK_SCAN_CONFIG_BUDGET`.
   * Absent or 0 when every chart found is in `charts`. Counted like the rest of
   * what a scan could not include, so `scanIsComplete` is false and a caller
   * that rescales "all the charts" does not take the ones it holds for all of them.
   */
  overBudget?: number;
  /**
   * Every shape the scan saw, slide by slide — only when it was asked for.
   *
   * The scan already has this in its hands and used to throw it away, keeping
   * the shapes that turned out to be charts and dropping the rest. That is the
   * right trade for the callers that rescale or repair charts, and the wrong one
   * for a diagnostic: "41 shapes became 79", "the chart landed ungrouped", "the
   * slide still holds what was there before" are all questions about the shapes
   * that are NOT charts, and answering them has meant asking the owner to save
   * the deck and upload it.
   *
   * Off by default. `items/name` is a per-shape string deck-wide, and the paths
   * that scan every slide on a live web host are exactly the ones that must not
   * pay for a diagnostic.
   */
  inventory?: SlideInventory[];
}

/** What one slide holds, as the deck scan saw it. */
export interface SlideInventory {
  slideId: string;
  /** Position in the deck at scan time — how a reader finds it by clicking. */
  index: number;
  /**
   * `width`/`height` are what let a reader ask whether a shape landed INSIDE the
   * slide and whether two of them collide. Optional like the rest: a host that
   * answers the collection has not necessarily answered every property on it,
   * and every one is read through `loadedValue` for that reason. Added
   * 2026-09-01 — no archived round carries them, so any consumer has to treat
   * their absence as "not measured" rather than as zero.
   */
  shapes: { id: string; name?: string; left?: number; top?: number; width?: number; height?: number }[];
  /** The slide's own count, when the host gave one — `shapes.length` short of it means a partial answer. */
  count?: number;
}

export { DECK_SCAN_CONFIG_BUDGET };

/**
 * Whether a scan saw the whole deck.
 *
 * Every caller that draws a conclusion from what a scan did NOT contain has to
 * ask this first. "No charts here" and "I could not look" are the same array.
 */
export function scanIsComplete(scan: DeckScan): boolean {
  return (
    !scan.countUnknown &&
    scan.unread === 0 &&
    scan.short === 0 &&
    scan.tagsUnread === 0 &&
    scan.nested.length === 0 &&
    !scan.overBudget
  );
}

/** What a scan missed, in words, or "" when it missed nothing. */
export function scanGap(scan: DeckScan): string {
  const parts: string[] = [];
  if (scan.countUnknown) parts.push("PowerPoint would not say how many slides the deck has");
  if (scan.unread)
    parts.push(`${scan.unread} of ${scan.slides} ${scan.slides === 1 ? "slide" : "slides"} would not answer`);
  if (scan.short)
    parts.push(
      scan.short === 1
        ? "1 slide answered with fewer shapes than it holds"
        : `${scan.short} slides answered with fewer shapes than they hold`,
    );
  if (scan.tagsUnread)
    parts.push(
      scan.tagsUnread === 1
        ? "1 shape would not say whether it is a chart"
        : `${scan.tagsUnread} shapes would not say whether they are charts`,
    );
  if (scan.nested.length) {
    // Named, because "ungroup it" is only an instruction if the reader can find
    // it: the slide, and the title when the stored config has one.
    // At most five, each title clipped: the deck's text is not ours to repeat at any length.
    const listed = scan.nested
      .slice(0, 5)
      .map((n) => `slide ${n.slide}${n.title ? ` "${clipDeckText(n.title)}"` : ""}`);
    const more = scan.nested.length - listed.length;
    const where = listed.join(", ") + (more > 0 ? `, and ${more} more` : "");
    parts.push(
      `${scan.nested.length} ${scan.nested.length === 1 ? "chart sits" : "charts sit"} inside a group you made (${where}), which a deck-wide read cannot reach — ` +
        `ungroup ${scan.nested.length === 1 ? "it" : "them"} first`,
    );
  }
  if (scan.overBudget)
    parts.push(
      `${scan.overBudget} ${scan.overBudget === 1 ? "chart is" : "charts are"} too large to read with the others (a deck-wide read keeps at most ` +
        `${DECK_SCAN_CONFIG_BUDGET / (1024 * 1024)} MiB of chart settings and part lists), so ${scan.overBudget === 1 ? "it was" : "they were"} left out`,
    );
  return parts.join("; ");
}

/** How many groups-inside-groups the scan follows before it calls the rest unknown. */
const NESTED_GROUP_DEPTH = 3;

/**
 * The charts hidden inside groups the USER made, and the groups it could not open.
 *
 * `readChartsPage` reads a slide's top-level shapes, which is all a slide lists.
 * A chart grouped with the user's own caption, logo or source note is no longer
 * top-level: its tag sits on a member of a group that carries none, so the
 * top-level read answers "not a chart" for the whole group and the scan reports
 * itself complete over a deck with a chart missing from it. Same Scale then
 * rescales the rest, says "applied to N charts", and the nested one keeps its own
 * axis. The same happens to an ungrouped chart whose loose parts the user grouped:
 * the tag is on a leaf anchor and a leaf keeps its tag when grouped.
 *
 * ONLY GROUPS THAT CARRY NO CHART TAG ARE OPENED, which is what keeps this cheap:
 * our own chart groups are tagged and are the overwhelming majority of groups on
 * a deck this add-in has drawn. Two syncs per level — the members' types, then
 * their tags — and none at all on a page with no group of the user's.
 *
 * ASKED ONLY OF SHAPES THE HOST CALLS A GROUP: `Shape.group` on anything else is
 * a GeneralException that poisons the sync it was queued in (`shapeGeometryByName`
 * carries the archive's count of that).
 *
 * A group that will not open is returned as `blind` and the caller counts it
 * with the tags nobody could ask about: "no chart in there" and "could not look"
 * must not be the same answer, here least of all.
 */
async function chartsInsideUserGroups(
  context: PowerPoint.RequestContext,
  groups: { slide: number; shape: PowerPoint.Shape }[],
  from: number,
  to: number,
  budget: { left: number },
): Promise<{ found: { slide: number; title?: string }[]; blind: number }> {
  const found: { slide: number; title?: string }[] = [];
  let blind = 0;
  let level = groups;
  for (let depth = 0; level.length && depth < NESTED_GROUP_DEPTH; depth++) {
    const opened = level.map((g) => {
      let members: PowerPoint.ShapeScopedCollection | undefined;
      try {
        members = (g.shape as unknown as { group?: { shapes?: PowerPoint.ShapeScopedCollection } }).group?.shapes;
        members?.load("items/type");
      } catch {
        members = undefined;
      }
      return { g, members };
    });
    trace("pane", "deck scan — opening groups the user made", { from, to: to - 1, groups: level.length, depth });
    const opening = `opening groups on slides ${from}-${to - 1}`;
    await step(opening, () => withTimeout(context.sync(), READBACK_TIMEOUT_MS, opening));
    const asked: {
      slide: number;
      shape: PowerPoint.Shape;
      key: PowerPoint.Tag;
      present?: boolean;
      read?: boolean;
      config?: string;
      title?: string;
    }[] = [];
    for (const { g, members } of opened) {
      const items = members && loadedItems(members);
      if (!items) {
        blind++;
        continue;
      }
      for (const shape of items) asked.push({ slide: g.slide, shape, key: configKeyOf(shape) });
    }
    const reading = `reading chart tags inside groups on slides ${from}-${to - 1}`;
    await step(reading, () => withTimeout(context.sync(), READBACK_TIMEOUT_MS, reading));
    // KEY FIRST, as the page's own tags are: a member's text is transferred only if it carries a config and only
    // while the budget is open. A nested chart whose text was not read is still a chart (counted, unnamed).
    for (const a of asked) {
      a.present = configPresent(a.key);
      untrack(a.key);
    }
    const carriers = asked.filter((a) => a.present);
    const valuing = `reading chart tag values inside groups on slides ${from}-${to - 1}`;
    if (carriers.length && budget.left > 0)
      await readChartTagValues(
        carriers.map((a) => a.shape),
        () => step(valuing, () => withTimeout(context.sync(), READBACK_TIMEOUT_MS, valuing)),
        (i, { config }) => {
          const text = configTagValue(config);
          carriers[i].read = true;
          carriers[i].config = text;
          carriers[i].title = text ? nestedTitle(text, budget) : undefined;
          return budget.left > 0;
        },
        undefined,
        configValueOf,
      );
    level = [];
    for (const a of asked) {
      if (a.present === undefined) blind++;
      else if (a.present && !(a.read && !a.config)) found.push({ slide: a.slide, title: a.title });
      else if (isGroupShape(a.shape)) level.push({ slide: a.slide, shape: a.shape });
      untrack(a.shape);
    }
  }
  // Still groups to open at the depth cap: not known to be empty of charts.
  return { found, blind: blind + level.length };
}

/**
 * The most config text, in characters, a nested chart is parsed for its title: a real config is a few kilobytes, and
 * a chart named without its title is still counted and still refused (`DeckScan.nested`).
 */
const NESTED_TITLE_MAX_CONFIG = 64 * 1024;

/**
 * The title of a chart found inside a user group, charged to the scan's budget like every config it holds.
 * Past the budget, or past `NESTED_TITLE_MAX_CONFIG`, the config is not parsed: twenty nested 31 MiB tags were
 * 36.8 s of parsing for a scan that then refused anyway. The budget is closed at zero, never below.
 */
function nestedTitle(configJson: string, budget: { left: number }): string | undefined {
  const fits = configJson.length <= budget.left && configJson.length <= NESTED_TITLE_MAX_CONFIG;
  budget.left = Math.max(0, budget.left - configJson.length);
  return fits ? titleOfConfig(configJson) : undefined;
}

/** The `title` a stored config carries, for naming a chart in words. Never throws. */
function titleOfConfig(configJson: string | undefined): string | undefined {
  if (!configJson) return undefined;
  try {
    const title = (JSON.parse(configJson) as { title?: unknown }).title;
    return typeof title === "string" && title.trim() ? title.trim() : undefined;
  } catch {
    return undefined;
  }
}

/** One shape of a page, and what the two tag reads (key, then text) said of it. */
interface Lookup {
  slideId: string;
  slide: number;
  shape: PowerPoint.Shape;
  key: PowerPoint.Tag;
  /** Whether the config tag is there; undefined where the host would not say. */
  present?: boolean;
  /** Its text was transferred (the budget was open when its turn came). */
  asked?: boolean;
  /** The text, when it was transferred and is one a chart may carry. */
  configJson?: string;
}

/**
 * The charts among a page's shapes, in order, within what the scan may still keep.
 *
 * KEY FIRST. `present` is read from the keys already synced; the text of a shape that carries a config is
 * transferred only while the budget is open (`readChartTagValues`), a batch per sync. A tag may hold 32 MiB, so
 * the charge used to land after a deck of them had been transferred whole, and every later page transferred its
 * tags after the budget had closed. A chart whose text was never asked for is counted as over budget, which is
 * what it is, and the scan is not complete. Counts the shapes whose config tag would not answer.
 */
async function chartsOfLookups(
  lookups: Lookup[],
  budget: { left: number },
  sync: () => Promise<void>,
): Promise<{ charts: { configJson: string; target: EditTarget }[]; tagsUnread: number; overBudget: number }> {
  let tagsUnread = 0;
  const charts: { configJson: string; target: EditTarget }[] = [];
  // Counted for every shape rather than only the ones that turned out to be charts: the question is how much of
  // the slide this scan could see, not how much of it was a chart.
  for (const l of lookups) {
    l.present = configPresent(l.key);
    if (l.present === undefined) tagsUnread++;
    untrack(l.key);
  }
  const carriers = lookups.filter((l) => l.present);
  // A closed budget has room for no chart, so nothing is asked of the host at all.
  if (budget.left <= 0) return { charts, tagsUnread, overBudget: carriers.length };
  const notAsked = await readChartTagValues(
    carriers.map((l) => l.shape),
    sync,
    (i, { config, parts, origin, draw }) => {
      const l = carriers[i];
      l.asked = true;
      l.configJson = configTagValue(config);
      const at = targetRef(l.shape);
      if (!l.configJson || !at) return true;
      rememberConfig(l.slideId, at.id, l.configJson);
      charts.push({
        configJson: l.configJson,
        target: {
          slideId: l.slideId,
          shapeId: at.id,
          left: at.left,
          top: at.top,
          origin: originOf(origin),
          ...nonceField(draw),
          partIds: partIdsOf(parts, at.id),
        },
      });
      return true;
    },
    undefined,
    undefined,
    budget,
  );
  return { charts, tagsUnread, overBudget: notAsked };
}

/** One page of a deck-wide chart scan. See `listChartsInDeck`. */
async function readChartsPage(
  from: number,
  to: number,
  withInventory: boolean,
  budget: { left: number },
  readBefore: ReadonlySet<string>,
): Promise<{
  charts: { configJson: string; target: EditTarget }[];
  /** The slides this page read that no page before it had. */
  slideIds: string[];
  overBudget: number;
  unread: number;
  short: number;
  tagsUnread: number;
  nested: { slide: number; title?: string }[];
  inventory: SlideInventory[];
}> {
  return ppRun(async (context) => {
    const perSlide = [];
    for (let i = from; i < to; i++) {
      const slide = context.presentation.slides.getItemAt(i);
      slide.load("id");
      // `items/type` is LAST, so everything that matches on the start of the spec
      // still sees the id first. It is what lets the tag read below tell a group
      // the user made from a shape that is simply not a chart — see
      // `chartsInsideUserGroups`.
      slide.shapes.load(
        withInventory
          ? "items/id,items/left,items/top,items/name,items/width,items/height,items/type"
          : "items/id,items/left,items/top,items/type",
      );
      // The slide's own count, queued in the same sync, purely to catch a
      // collection that answers SHORT without throwing. A scalar rather than a
      // load, so it does not count against the >50-item load ceiling
      // (office-js#4272) that `READBACK_PAGE` exists for. `getCount` can throw
      // on the spot on a host that does not offer it, which costs the
      // corroboration and nothing else.
      let count: { value: number } | undefined;
      try {
        count = slide.shapes.getCount();
      } catch {
        count = undefined;
      }
      perSlide.push({ slide, count, index: i });
    }
    /**
     * TRACED BEFORE THE SYNC, because after it there may be no host left.
     *
     * 41 of the last 60 4:3 crashes have `collecting deck evidence — scanning`
     * as the final line in their record — the pane's announcement one statement
     * before `listChartsInDeck` is called — and NOTHING inside the scan has ever
     * appeared after it. `step` traces only on a thrown error, so a host that
     * simply stops answering leaves the whole scan a hole, and every one of
     * those 41 records says only "it died somewhere in here".
     *
     * "Somewhere in here" spans a slide count, a page of queued loads, and two
     * separate syncs. These lines separate them.
     *
     * PER PAGE, NOT PER SLIDE, and that is a correction worth writing down: the
     * obvious instrument is to name the slide the host died on, and this loader
     * CANNOT — every slide in the page is queued as proxies and settled in the
     * ONE sync below. There is no per-slide host call to sit between. What the
     * page range and the queue size can say is how much was asked for in the
     * call that did not come back, which is the question `READBACK_PAGE` is an
     * answer to anyway.
     *
     * `syncs` rides along so a crashed record carries the count too; see
     * `syncsSoFar` for why that number is the one office-js#6329 makes
     * interesting.
     */
    trace("pane", "deck scan — settling a page of slides", {
      from,
      to: to - 1,
      slides: to - from,
      withInventory,
      syncs: syncsSoFar(),
    });
    await step(`reading slides ${from}-${to - 1} for charts`, () =>
      withTimeout(context.sync(), READBACK_TIMEOUT_MS, `reading slides ${from}-${to - 1} for charts`),
    );

    let unread = 0;
    let short = 0;
    const lookups: Lookup[] = [];
    const inventory: SlideInventory[] = [];
    const slideIds: string[] = [];
    for (const { slide, count, index } of perSlide) {
      // A slide whose shape collection the host did not answer tells us
      // nothing, and must not be read as "no charts on this one": it is a
      // slide whose charts a deck-wide rescale would silently skip.
      const shapes = loadedItems(slide.shapes);
      const slideId = loadedValue(() => slide.id);
      if (!shapes || typeof slideId !== "string") {
        unread++;
        continue;
      }
      // Pushed onto this page by a slide put in before it: the page before has it.
      if (readBefore.has(slideId)) continue;
      slideIds.push(slideId);
      // Corroborate only when there is something to corroborate with. A count
      // the host would not give leaves the read exactly as trusted as it was —
      // never LESS, or every slide would look short on a host without getCount.
      const n = count ? loadedValue(() => count.value) : undefined;
      if (typeof n === "number" && shapes.length < n) short++;
      if (withInventory) {
        inventory.push({
          slideId,
          index,
          // Every property read through `loadedValue`, because a host that
          // answered the collection has not necessarily answered every property
          // on it — and a diagnostic that throws while describing the deck is
          // worse than one that reports a shape with no name.
          shapes: shapes.map((shape) => {
            const at = { id: loadedValue(() => shape.id) };
            return {
              id: typeof at.id === "string" ? at.id : "",
              name: loadedValue(() => (shape as unknown as { name: string }).name),
              left: loadedValue(() => shape.left),
              top: loadedValue(() => shape.top),
              // EXTENT, WITHOUT WHICH THE INVENTORY CANNOT WITNESS THE ONE CLASS
              // OF DEFECT IT BACKSTOPS. With only an origin, a chart that landed
              // 200pt off the right edge is recorded identically to one that
              // fits, and two charts drawn over each other identically to two
              // side by side. Across all 322 archived rounds 10,362 shapes carry
              // a numeric left/top and not one carries a size — so the only
              // geometry fault the archive can express is an origin outside the
              // slide, and the off-slide chart found on 2026-09-01 was visible
              // only because that failure happened to move the origin rather
              // than the extent.
              width: loadedValue(() => shape.width),
              height: loadedValue(() => shape.height),
            };
          }),
          ...(typeof n === "number" ? { count: n } : {}),
        });
      }
      // Not a placeholder's tags: see `isPlaceholderShape`. A date placeholder
      // rejected this page's whole tag sync, so the page was counted unread,
      // the scan was never complete, and deck-wide Same Scale refused with
      // "Try again" on a deck where trying again could never work.
      for (const shape of shapes)
        if (!isPlaceholderShape(shape)) lookups.push({ slideId, slide: index + 1, shape, key: configKeyOf(shape) });
    }
    // THE SECOND SYNC OF THE PAGE, and the heavier one: it settles a tag read
    // per shape rather than per slide, so its payload grows with what the deck
    // holds while the line above grows only with slide count. A record ending
    // here rather than above says the slide loads came back and the tag reads
    // did not, which are different failures and were indistinguishable.
    trace("pane", "deck scan — settling chart tags", {
      from,
      to: to - 1,
      shapes: lookups.length,
      syncs: syncsSoFar(),
    });
    await step(`reading chart tags on slides ${from}-${to - 1}`, () =>
      withTimeout(context.sync(), READBACK_TIMEOUT_MS, `reading chart tags on slides ${from}-${to - 1}`),
    );

    const values = `reading chart tag values on slides ${from}-${to - 1}`;
    const read = await chartsOfLookups(lookups, budget, () =>
      step(values, () => withTimeout(context.sync(), READBACK_TIMEOUT_MS, values)),
    );
    const { charts, overBudget } = read;
    let tagsUnread = read.tagsUnread;
    // group whose own config tag ANSWERED "none" is not one of ours (every chart
    // group of ours carries the tag), so it is the user's — and a chart grouped
    // with their own caption is a member of it. See `chartsInsideUserGroups`.
    //
    // Best-effort in the one sense that matters: whatever this page already
    // found stands whether or not the descent finishes. A descent that fails
    // marks its groups unknown rather than empty.
    const userGroups = lookups
      .filter((l) => isGroupShape(l.shape) && (l.present === false || (l.asked && !l.configJson)))
      .map((l) => ({ slide: l.slide, shape: l.shape }));
    let nested: { slide: number; title?: string }[] = [];
    if (userGroups.length && supports("1.8")) {
      try {
        const inside = await chartsInsideUserGroups(context, userGroups, from, to, budget);
        nested = inside.found;
        tagsUnread += inside.blind;
      } catch (err) {
        tagsUnread += userGroups.length;
        trace("pane", "deck scan — a group the user made would not open", {
          from,
          to: to - 1,
          groups: userGroups.length,
          error: errorText(err),
        });
      }
    }
    // Every value we need is now a plain string/number in `charts`; drop the
    // whole proxy sweep (one shape + its tags per shape, deck-wide) from memory.
    for (const l of lookups) untrack(l.shape);
    return { charts, slideIds, overBudget, unread, short, tagsUnread, nested, inventory };
  });
}

/** How often a scan asks again whether the deck grew: a deck that grows for ever is not read for ever. */
const MAX_RECOUNTS = 3;

/**
 * Find every SSF Charts in the deck (any shape carrying the config tag),
 * across all slides. Used by "Same scale" to re-render charts together.
 *
 * Paged, and a page that will not read is skipped rather than fatal — the same
 * rule the repair pass already lives by (`readAddedSlides`), for the same
 * reason. This used to queue one shape-collection load per slide into a SINGLE
 * sync and then read every `.items` straight: on a 38-slide deck in PowerPoint
 * on the web that is exactly the request the host answers incompletely, and one
 * unanswered collection threw `PropertyNotLoaded` at `ShapeCollection.items`
 * out of the whole call. Same Scale then reported a crash rather than rescaling
 * the 37 charts it could see, and so did every scenario in the self-test that
 * starts by asking what is in the deck.
 *
 * What is skipped is RETURNED, not merely traced. It used to be traced only,
 * and tracing is off by default — so the one fact that makes this scan safe to
 * act on reached nobody in ordinary use, and every caller drew conclusions from
 * an array that could not tell "no charts here" from "I could not look". See
 * `DeckScan`, and `scanIsComplete` for the question every such caller owes.
 */
export async function listChartsInDeck(opts: { withInventory?: boolean } = {}): Promise<DeckScan> {
  const t0 = Date.now();
  /**
   * THE FIRST HOST CALL OF THE SCAN, named before it is made.
   *
   * `slideCount()` is a sync of its own and it runs before any page does, so a
   * record that stops between this line and the page line below died asking the
   * deck how big it is — which is a different fault from dying while reading
   * one. Without it those two are the same silence, and the silence is all 41
   * of the recent 4:3 crash records have.
   */
  trace("pane", "deck scan — asking how many slides", { withInventory: !!opts.withInventory, syncs: syncsSoFar() });
  const answered = await slideCount();
  // A count that never came back is not an empty deck: the scan reads nothing and says so (`countUnknown`).
  const countKnown = typeof answered === "number" && Number.isFinite(answered);
  let total = countKnown ? answered : 0;
  const charts: { configJson: string; target: EditTarget }[] = [];
  const inventory: SlideInventory[] = [];
  const slidesRead = new Set<string>();
  let unread = 0;
  let short = 0;
  let tagsUnread = 0;
  const nested: DeckScan["nested"] = [];
  let overBudget = 0;
  const budget = { left: DECK_SCAN_CONFIG_BUDGET };
  let recounts = 0;
  let failed = false;
  for (let start = 0; start < total;) {
    const end = Math.min(start + READBACK_PAGE, total);
    try {
      const page = await readChartsPage(start, end, !!opts.withInventory, budget, slidesRead);
      for (const id of page.slideIds) slidesRead.add(id);
      pushAll(charts, page.charts);
      pushAll(inventory, page.inventory);
      unread += page.unread;
      short += page.short;
      tagsUnread += page.tagsUnread;
      pushAll(nested, page.nested);
      overBudget += page.overBudget;
      /**
       * WHAT THIS PAGE ACTUALLY CONTRIBUTED, because the aggregate below cannot
       * say and the second page has never run on a live host.
       *
       * `readChartsPage` traces what it ASKED for — the range, the slide count,
       * the shapes looked up — and then its findings were merged here in
       * silence. So a page that ran and contributed nothing looked exactly like
       * a page of slides that hold no charts, and a shortfall could not be
       * attributed to a page. That is the failure a paging loop actually has,
       * and it was the one thing the instrument could not see.
       *
       * `chartsSoFar` is the running total on purpose: it is what shows the
       * merge happening rather than merely the page returning. A page whose
       * findings were dropped leaves it flat while `charts` is non-zero.
       */
      trace("pane", "deck scan — a page came back", {
        from: start,
        to: end - 1,
        charts: page.charts.length,
        unread: page.unread,
        short: page.short,
        tagsUnread: page.tagsUnread,
        nested: page.nested.length,
        chartsSoFar: charts.length,
      });
    } catch (err) {
      // A page whose sync rejected told us nothing about any slide on it: those no other pass read are counted below.
      failed = true;
      /**
       * AND IT USED TO SAY NOTHING AT ALL. This catch swallowed the error and
       * added the page to `unread`, so a failed page reached the reader as a
       * larger number in the total and nothing else — not which page, not why,
       * not even that one had failed rather than a deck simply being
       * unreadable. On a one-page deck that is survivable; on the multi-page
       * scan this loop exists for, it is the whole diagnosis.
       */
      trace("pane", "deck scan — a page did not come back", {
        from: start,
        to: end - 1,
        slides: end - start,
        error: errorText(err),
      });
    }
    // A slide put in or moved while a long deck is read stands past the count taken at the start, or on a page already
    // read. So the count is asked again after the last page, and where fewer slides came back the deck is gone over once
    // more: the slides it has already are passed by.
    if (end === total && total > READBACK_PAGE && recounts++ < MAX_RECOUNTS) {
      const now = await slideCount().catch(() => total);
      if (Number.isFinite(now)) total = now;
      if (!failed && unread === 0 && slidesRead.size < total) {
        start = 0;
        continue;
      }
    }
    start = end;
  }
  unread += Math.max(0, total - slidesRead.size - unread);
  const scan = {
    charts,
    unread,
    short,
    tagsUnread,
    nested,
    ...(overBudget ? { overBudget } : {}),
    slides: total,
    ...(countKnown ? {} : { countUnknown: true as const }),
    ...(opts.withInventory ? { inventory } : {}),
  };
  // ALWAYS, not only when the scan came back short.
  //
  // This used to trace on failure alone, which made every deck scan in every
  // round invisible — and the battery scans the deck a dozen times a round,
  // once per scenario through `probeCharts`. Round 10 is what that costs: `stop
  // a run part-way` reported 39.4 seconds against 2.6-3.2s in the eight rounds
  // before it, and the log had a 39-second HOLE where the scan was. The stop
  // itself was instant; the verification after it was not, and nothing said so.
  //
  // It is also the one operation the quadratic-cost finding predicts should
  // grow worst — it reads every slide's shapes, on a deck the battery is
  // steadily adding to — and it was the one operation never measured.
  //
  // A value recorded only on failures cannot be compared against anything.
  // That is the third time this session; `idleMs`, `afterAnswering` and the
  // settle's labels were the others.
  trace("pane", "scanned the deck for charts", {
    ms: Date.now() - t0,
    slides: total,
    charts: charts.length,
    unread,
    short,
    tagsUnread,
    nested: nested.length,
    overBudget,
    complete: scanIsComplete(scan),
  });
  return scan;
}
