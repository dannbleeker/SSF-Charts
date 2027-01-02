/**
 * Reading the deck back: which slides hold charts of ours, and what each one says.
 */
import { rememberConfig } from "./prior-config";
import { say, sayCount } from "./said";
import { trace } from "../core/trace";
import { clipDeckText } from "../core/deck-text";
import { loadedItems, loadedValue, untrack } from "./office-proxy-read";
import { errorText } from "./office-error-text";
import { type EditTarget, targetRef } from "./render-types";
import { ppRun, step, syncsSoFar } from "./host-run";
import { boundedSync, withTimeout } from "./host-deadline";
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
  noGroupField,
} from "./chart-tags";
import { supports } from "./host-support";
import { idsOf, slideCount } from "./deck-slides";
import { pushAll } from "../core/agg";

/**
 * What a deck-wide chart scan found, AND what it could not see: "no charts on this slide" and "this slide told us
 * nothing" must stay different answers (a bare array cannot say which).
 *
 * Ways a scan can be short, kept apart because they are found by different reads and a caller may care about only one:
 *
 * - `unread`  — the slide would not describe itself at all.
 * - `short`   — the slide's shape collection came back with fewer shapes than the slide's own count (seen on a real
 *               host: 15 shapes of 19).
 * - `tagsUnread` — a shape's config tag would not answer either way.
 * - `nested`, `overBudget`, `countUnknown`: see below.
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
   * Charts that sit INSIDE a group the user made, one entry per chart: its 1-based slide number and the title its stored
   * config carries.
   *
   * A slide lists only its top-level shapes, so a chart grouped with a caption or logo is a MEMBER of a group the user
   * owns, and the top-level read answers "no tag" for that group. The host answered everything it was asked, so
   * `unread`, `short` and `tagsUnread` stay zero. This counts what could not be INCLUDED, not what could not be read:
   * the update path resolves a chart by its shape id off the slide, which a grouped child cannot be, so finding these
   * is a reason to refuse, not a way to rescale them.
   */
  nested: { slide: number; title?: string }[];
  /**
   * Charts left out because holding their config text would pass `DECK_SCAN_CONFIG_BUDGET`. Absent or 0 when every
   * chart found is in `charts`. Counted like the rest of what a scan could not include, so `scanIsComplete` is false.
   */
  overBudget?: number;
  /**
   * Every shape the scan saw, slide by slide; only when asked for. Off by default: `items/name` is a per-shape string
   * deck-wide, and the paths that scan every slide on a live web host must not pay for a diagnostic.
   */
  inventory?: SlideInventory[];
}

/** What one slide holds, as the deck scan saw it. */
export interface SlideInventory {
  slideId: string;
  /** Position in the deck at scan time. */
  index: number;
  /**
   * Every property is optional and read through `loadedValue`: a host that answers the collection has not necessarily
   * answered every property on it. An absent one is "not measured", not zero.
   */
  shapes: { id: string; name?: string; left?: number; top?: number; width?: number; height?: number }[];
  /** The slide's own count, when the host gave one — `shapes.length` short of it means a partial answer. */
  count?: number;
}

export { DECK_SCAN_CONFIG_BUDGET };

/**
 * Whether a scan saw the whole deck. Every caller that draws a conclusion from what a scan did NOT contain must ask
 * this first: "no charts here" and "I could not look" are the same array.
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
  if (scan.countUnknown) parts.push(say("PowerPoint would not say how many slides the deck has"));
  if (scan.unread)
    parts.push(
      sayCount(scan.slides, "{unread} of 1 slide would not answer", "{unread} of {n} slides would not answer", {
        unread: scan.unread,
      }),
    );
  if (scan.short)
    parts.push(
      sayCount(
        scan.short,
        "1 slide answered with fewer shapes than it holds",
        "{n} slides answered with fewer shapes than they hold",
      ),
    );
  if (scan.tagsUnread)
    parts.push(
      sayCount(
        scan.tagsUnread,
        "1 shape would not say whether it is a chart",
        "{n} shapes would not say whether they are charts",
      ),
    );
  if (scan.nested.length) {
    // Named (slide, and title when the config has one) so "ungroup it" can be followed. At most five, each title
    // clipped: the deck's text is not ours to repeat at any length.
    const named = scan.nested.map(({ slide, title }) =>
      title ? say('slide {slide} "{title}"', { slide, title: clipDeckText(title) }) : say("slide {slide}", { slide }),
    );
    // Two untitled charts of one slide are one place.
    const places = [...new Set(named)];
    const listed = places.slice(0, 5);
    const more = places.length - listed.length;
    const where = listed.join(", ") + (more > 0 ? `, ${say("and {more} more", { more })}` : "");
    parts.push(
      sayCount(
        scan.nested.length,
        "1 chart sits inside a group you made ({where}), which a deck-wide read cannot reach — ungroup it first",
        "{n} charts were grouped by you ({where}), which a deck-wide read cannot reach — ungroup them first",
        { where },
      ),
    );
  }
  if (scan.overBudget)
    parts.push(
      sayCount(
        scan.overBudget,
        "1 chart is too large to read with the others (a deck-wide read keeps at most {mb} MiB of chart settings and part lists), so it was left out",
        "{n} charts are too large to read with the others (a deck-wide read keeps at most {mb} MiB of chart settings and part lists), so they were left out",
        { mb: DECK_SCAN_CONFIG_BUDGET / (1024 * 1024) },
      ),
    );
  return parts.join("; ");
}

/**
 * How many groups-inside-groups the scan follows before it calls the rest unknown. Far past what a person nests, as a
 * group left unopened reads as one PowerPoint did not answer for; a level costs two syncs only while groups remain.
 */
const NESTED_GROUP_DEPTH = 32;

/**
 * The charts hidden inside groups the USER made, and the groups it could not open.
 *
 * `readChartsPage` reads only a slide's top-level shapes, so a chart grouped with the user's own caption or logo reads as
 * "not a chart" for the whole group, and without this the scan would report itself complete over a deck with a chart
 * missing. The same holds for an ungrouped chart whose loose parts the user grouped: a leaf keeps its tag when grouped.
 *
 * ONLY GROUPS THAT CARRY NO CHART TAG ARE OPENED, which keeps this cheap: our own chart groups are tagged. Two syncs per
 * level (the members' types, then their tags), and none on a page with no group of the user's.
 *
 * ASKED ONLY OF SHAPES THE HOST CALLS A GROUP: `Shape.group` on anything else is a GeneralException that poisons the
 * sync it was queued in (measured; see `shapeGeometryByName`).
 *
 * A group that will not open is returned as `blind`, counted with the tags nobody could ask about. That includes a host
 * that refuses the whole read: what was found before it stands, and this never throws.
 */
export async function chartsInsideUserGroups(
  context: PowerPoint.RequestContext,
  groups: { slide: number; shape: PowerPoint.Shape }[],
  from: number,
  to: number,
  budget: { left: number },
): Promise<{ found: { slide: number; title?: string }[]; blind: number; ids: string[] }> {
  const found: { slide: number; title?: string }[] = [];
  const ids: string[] = [];
  let blind = 0;
  let level = groups;
  for (let depth = 0; level.length && depth < NESTED_GROUP_DEPTH; depth++) {
    try {
      level = await openGroupLevel(context, level, { from, to, depth }, budget, { found, ids }, () => blind++);
    } catch (err) {
      trace("pane", "a group the user made would not open", { from, groups: level.length, error: errorText(err) });
      break;
    }
  }
  // Groups still unopened, refused or at the depth cap: not known to be empty of charts.
  return { found, blind: blind + level.length, ids };
}

/** One level of `chartsInsideUserGroups`: adds what it finds to `found` and returns the groups to open next. */
async function openGroupLevel(
  context: PowerPoint.RequestContext,
  level: { slide: number; shape: PowerPoint.Shape }[],
  { from, to, depth }: { from: number; to: number; depth: number },
  budget: { left: number },
  { found, ids }: { found: { slide: number; title?: string }[]; ids: string[] },
  countBlind: () => void,
): Promise<{ slide: number; shape: PowerPoint.Shape }[]> {
  const opened = level.map((g) => {
    let members: PowerPoint.ShapeScopedCollection | undefined;
    try {
      members = (g.shape as unknown as { group?: { shapes?: PowerPoint.ShapeScopedCollection } }).group?.shapes;
      members?.load("items/id,items/type");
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
      countBlind();
      continue;
    }
    for (const shape of items) asked.push({ slide: g.slide, shape, key: configKeyOf(shape) });
  }
  const reading = `reading chart tags inside groups on slides ${from}-${to - 1}`;
  await step(reading, () => withTimeout(context.sync(), READBACK_TIMEOUT_MS, reading));
  // KEY FIRST, as the page's own tags are: a member's text is transferred only if it carries a config and only while
  // the budget is open. A nested chart whose text was not read is still a chart (counted, unnamed).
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
  const next: { slide: number; shape: PowerPoint.Shape }[] = [];
  for (const a of asked) {
    if (a.present === undefined) countBlind();
    // A key and no settings: a chart is there and could not be read, as `chartsOfLookups` counts one on the slide itself.
    else if (a.present && a.read && !a.config) countBlind();
    else if (a.present) {
      found.push({ slide: a.slide, title: a.title });
      const id = loadedValue(() => a.shape.id);
      if (id) ids.push(id);
    } else if (isGroupShape(a.shape)) next.push({ slide: a.slide, shape: a.shape });
    untrack(a.shape);
  }
  return next;
}

/**
 * The most config text, in characters, a nested chart is parsed for its title: a real config is a few kilobytes, and a
 * chart named without its title is still counted and refused (`DeckScan.nested`).
 */
const NESTED_TITLE_MAX_CONFIG = 64 * 1024;

/**
 * The title of a chart found inside a user group, charged to the scan's budget like every config it holds.
 * Past the budget, or past `NESTED_TITLE_MAX_CONFIG`, the config is not parsed (twenty nested 31 MiB tags took 36.8 s to
 * parse, measured, for a scan that then refused anyway). The budget is closed at zero, never below.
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
 * KEY FIRST. `present` is read from the keys already synced; the text of a shape that carries a config is transferred
 * only while the budget is open (`readChartTagValues`), a batch per sync, because a tag may hold 32 MiB. A chart whose
 * text was never asked for is counted as over budget, and the scan is not complete. Counts the shapes whose config tag
 * would not answer.
 */
async function chartsOfLookups(
  lookups: Lookup[],
  budget: { left: number },
  sync: () => Promise<void>,
): Promise<{ charts: { configJson: string; target: EditTarget }[]; tagsUnread: number; overBudget: number }> {
  let tagsUnread = 0;
  const charts: { configJson: string; target: EditTarget }[] = [];
  // Counted for every shape, not only the charts: the question is how much of the slide the scan could see.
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
      if (!l.configJson || !at) {
        // The key said this is a chart and its settings did not read: one the scan could not see.
        tagsUnread++;
        return true;
      }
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
          ...noGroupField(l.shape),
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
      // `items/type` is LAST, so everything that matches on the start of the spec still sees the id first. It lets the
      // tag read below tell a group the user made from a shape that is not a chart (`chartsInsideUserGroups`).
      slide.shapes.load(
        withInventory
          ? "items/id,items/left,items/top,items/name,items/width,items/height,items/type"
          : "items/id,items/left,items/top,items/type",
      );
      // The slide's own count, queued in the same sync, to catch a collection that answers SHORT without throwing.
      // `getCount` can throw on the spot on a host that does not offer it, which costs only the corroboration.
      let count: { value: number } | undefined;
      try {
        count = slide.shapes.getCount();
      } catch {
        count = undefined;
      }
      perSlide.push({ slide, count, index: i });
    }
    // Traced BEFORE the sync, because after it there may be no host left (crashes were recorded with this as the last
    // line, and `step` traces only on a thrown error). Per page, not per slide: every slide of a page is settled in ONE
    // sync, so the page range and queue size are all that can be said of the call that did not come back. `syncs`
    // rides along (see `syncsSoFar`, office-js#6329).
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
      // A slide whose shape collection the host did not answer tells us nothing, and is not "no charts on this one".
      const shapes = loadedItems(slide.shapes);
      const slideId = loadedValue(() => slide.id);
      if (!shapes || typeof slideId !== "string") {
        unread++;
        continue;
      }
      // Pushed onto this page by a slide put in before it: the page before has it.
      if (readBefore.has(slideId)) continue;
      slideIds.push(slideId);
      // Corroborate only when the host gave a count: without one the read stays as trusted as it was, or every slide
      // would look short on a host without getCount.
      const n = count ? loadedValue(() => count.value) : undefined;
      if (typeof n === "number" && shapes.length < n) short++;
      if (withInventory) {
        inventory.push({
          slideId,
          index,
          // Every property through `loadedValue`: a diagnostic that throws while describing the deck is worse than one
          // that reports a shape with no name.
          shapes: shapes.map((shape) => {
            const at = { id: loadedValue(() => shape.id) };
            return {
              id: typeof at.id === "string" ? at.id : "",
              name: loadedValue(() => (shape as unknown as { name: string }).name),
              left: loadedValue(() => shape.left),
              top: loadedValue(() => shape.top),
              // Extent: with only an origin, a chart that landed off the right edge or over another chart is recorded
              // like one that fits.
              width: loadedValue(() => shape.width),
              height: loadedValue(() => shape.height),
            };
          }),
          ...(typeof n === "number" ? { count: n } : {}),
        });
      }
      // Not a placeholder's tags (`isPlaceholderShape`): a date placeholder rejects the page's whole tag sync, which
      // would leave the scan forever incomplete.
      for (const shape of shapes)
        if (!isPlaceholderShape(shape)) lookups.push({ slideId, slide: index + 1, shape, key: configKeyOf(shape) });
    }
    // The page's second sync, the heavier one (a tag read per shape): traced so a record ending here says the slide loads
    // came back and the tag reads did not.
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
    // A group whose own config tag ANSWERED "none" is not one of ours (every chart group of ours carries the tag), so it
    // is the user's (`chartsInsideUserGroups`). Best effort: what the page already found stands, and a descent that fails
    // marks its groups unknown rather than empty.
    const userGroups = lookups
      .filter((l) => isGroupShape(l.shape) && (l.present === false || (l.asked && !l.configJson)))
      .map((l) => ({ slide: l.slide, shape: l.shape }));
    let nested: { slide: number; title?: string }[] = [];
    if (userGroups.length && supports("1.8")) {
      const inside = await chartsInsideUserGroups(context, userGroups, from, to, budget);
      nested = inside.found;
      tagsUnread += inside.blind;
    }
    // Every value needed is now plain data in `charts`; drop the proxy sweep from memory.
    for (const l of lookups) untrack(l.shape);
    return { charts, slideIds, overBudget, unread, short, tagsUnread, nested, inventory };
  });
}

/** How often a scan asks again whether the deck grew: a deck that grows for ever is not read for ever. */
const MAX_RECOUNTS = 3;

/**
 * The deck's size as it is now, and how many of the slides `read` it no longer lists, in one sync. A list shorter than
 * the count says nothing of what was taken out.
 */
async function recount(read: ReadonlySet<string>): Promise<{ total: number; gone: number }> {
  return ppRun(async (context) => {
    const slides = context.presentation.slides;
    slides.load("items/id");
    const count = slides.getCount();
    await boundedSync(context, "counting the deck's slides", READBACK_TIMEOUT_MS);
    const listed = idsOf(slides);
    const ids = listed?.length === count.value ? new Set(listed) : undefined;
    return { total: count.value, gone: ids ? [...read].filter((id) => !ids.has(id)).length : 0 };
  });
}

/**
 * Find every SSF Charts in the deck (any shape carrying the config tag), across all slides, for "Same scale".
 *
 * Paged, and a page that will not read is skipped rather than fatal, as in the repair pass (`readAddedSlides`): queuing
 * one shape-collection load per slide into a SINGLE sync is a request PowerPoint on the web answers incompletely on a
 * 38-slide deck (measured), throwing `PropertyNotLoaded` at `ShapeCollection.items`. What is skipped is RETURNED, not
 * only traced (tracing is off by default): see `DeckScan` and `scanIsComplete`.
 */
export async function listChartsInDeck(opts: { withInventory?: boolean } = {}): Promise<DeckScan> {
  const t0 = Date.now();
  // The first host call of the scan, traced before it is made: `slideCount()` is a sync of its own, so a record stopping
  // here died asking how big the deck is, not reading a page.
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
  // Slides read and since taken out of the deck: they stand for none of the slides the count now holds.
  let gone = 0;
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
      // What this page contributed, so a shortfall can be attributed to a page. `chartsSoFar` is the running total on
      // purpose: it shows the merge happening; a page whose findings were dropped leaves it flat while `charts` is non-zero.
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
      const now = await recount(slidesRead).catch(() => ({ total, gone }));
      if (Number.isFinite(now.total)) total = now.total;
      gone = now.gone;
      if (!failed && unread === 0 && slidesRead.size - gone < total) {
        start = 0;
        continue;
      }
    }
    start = end;
  }
  unread += Math.max(0, total - (slidesRead.size - gone) - unread);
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
  // Always traced, not only when the scan came back short: it reads every slide's shapes, so its cost grows with the
  // deck, and a value recorded only on failures cannot be compared against anything.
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
