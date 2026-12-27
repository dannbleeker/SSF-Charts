/**
 * The tag keys a drawn chart carries and the readers of them, plus the group name and the shape-kind predicates every reader shares.
 */
import { MAX_CONFIG_LEVELS } from "../core/config-parts";
import { loadedValue, tagValue, untrack } from "./office-proxy-read";
import type { EditTarget } from "./render-types";

/**
 * Tag key under which the chart's serialized config is persisted. The `POWERCHART_` prefix STAYS after the rename to SSF Charts:
 * every one of these strings is written INTO THE USER'S DECK and read back to recognise a chart as ours, so renaming one makes every
 * chart inserted by an earlier build silently stop being found. The same applies to `GROUP_NAME`, `NOT_COMPLETE_NAME` and the
 * manifest's `<Id>` GUID. A change would be a migration (read both names for a release or two, write only the new), not a
 * find-and-replace.
 */
export const CHART_TAG = "POWERCHART_CONFIG";

/**
 * Tag key under which an UNGROUPED chart records its other shapes' ids: the group the host would not make, written down. Without it
 * an in-place update that deletes only the tagged shape leaves the other shapes under the redraw, so the slide gains a chart's worth
 * of orphans per edit. Absent on a grouped chart (deleting the one shape deletes the chart) and on charts inserted before it
 * existed; both fall back to deleting the tagged shape.
 */
export const CHART_PARTS_TAG = "POWERCHART_PARTS";

/**
 * Tag key under which every PART of an ungrouped chart records which chart drew it: `<anchorId>:<nonce>`, the id of the chart's
 * anchor (the shape carrying its config and parts tags) and the anchor's DRAW NONCE.
 *
 * The parts list is the one tag a deck we did not write can forge, since it sits on the forger's own shape and names any ids. This
 * one sits on the VICTIM's shapes, which a forger cannot write. Update deletes a listed part only when it equals the anchor id AND
 * the anchor's current `CHART_DRAW_TAG` (`parts-named.ts`). The id alone is not enough: an id is freed when a shape is deleted, and
 * a Ctrl+D copy keeps naming the deleted original, so a chart landing on the freed id would own the copy's parts. The nonce is random
 * per draw and sits on the anchor. A Ctrl+D copy gets a new anchor id and copies every tag verbatim, so the copy's parts name the
 * original and the copy deletes none of them. Written by `owner-tags.ts` after the config tag has committed; a part without it was
 * drawn by an older build, or its write was refused, and falls back to the older rules.
 */
export const CHART_OWNER_TAG = "POWERCHART_OWNER";

/**
 * Tag key under which a chart's anchor holds the random nonce of the draw that made its parts: written before any part is tagged
 * (`owner-tags.ts`), never copied into a part, new for every anchor. It is the half of an owner tag that a reused id cannot supply
 * (see `CHART_OWNER_TAG`). A chart with no parts to tag (grouped, a picture) gets one too, because the edit target remembers it
 * (`EditTarget.nonce`) and `anchor-proof.ts` checks it.
 */
export const CHART_DRAW_TAG = "POWERCHART_DRAW";

/**
 * Tag key under which a chart records the FRAME ORIGIN it was drawn at. The only origin an in-place update otherwise had was the
 * tagged shape's `left`/`top`, which is not the frame origin (a group's bounding box is the origin plus the scene's ink offset;
 * ungrouped it is `created[0]`), so feeding it back shifted the chart, and the shift COMPOUNDED on every update (measured: +8pt per
 * cycle grouped, +285pt ungrouped). Recording the origin makes the update idempotent. Absent on charts inserted before it existed,
 * which use the shape position.
 */
export const CHART_ORIGIN_TAG = "POWERCHART_ORIGIN";

/*
 * The tag anchor is `created[0]`. Moving it to the LAST shape drawn (with the draw loop's `load("id")` one shape behind, so that
 * shape stays unresolved for the tag write) was tried and measured at no effect on the host it was for (five rounds across four
 * builds, same-build pairs). Grouping is what saves a config, not the tag handle: grouped charts lose it 2% of the time, ungrouped
 * 66%. The anchor only affects the ungrouped fallback.
 */

/**
 * A fingerprint of the scene this chart was DRAWN from, read by the in-place update to decide whether the scene it rebuilds from the
 * stored config is the one on the slide (see `sceneFingerprint`): without it a chart drawn by an older engine would stay stale where
 * a redraw repairs it. Its own tag, not a config field, because the config is a document the user edits, exports and pastes between
 * decks. A chart without it takes the redraw.
 */
export const CHART_SCENE_TAG = "POWERCHART_SCENE";

/**
 * Slide-level tag written on every demo-deck slide: a JSON envelope carrying the item's title, so a blank readback can NAME the
 * missing chart. Needs PowerPointApi 1.3 (skipped without it). Not read by the update path; for the regression self-check only.
 */
export const DEMO_SLOT_TAG = "POWERCHART_DEMO_SLOT";

/**
 * The most CHARACTERS a config tag may hold (UTF-16 code units, what `string.length` counts), checked before anything parses it. The
 * largest config the engine accepts is 4096 categories x 256 series (`MAX_CATEGORIES` x `MAX_SERIES` in core/chart.ts), 1,048,576
 * numbers of at most 25 characters each, so 26.2 MB; labels, names and options fit in the margin up to 32 MiB. A tag over it is not
 * the pane's: it reads as no config and is never parsed.
 */
export const MAX_CONFIG_TAG_CHARS = 32 * 1024 * 1024;

/** Does JSON text nest deeper than any chart does? Asked of the text: parsing 32 MiB of brackets takes over ten seconds. */
function nestedTooDeep(json: string): boolean {
  let levels = 0;
  let quoted = false;
  for (let i = 0; i < json.length; i++) {
    const c = json[i];
    if (quoted) {
      if (c === "\\") i++;
      else if (c === '"') quoted = false;
    } else if (c === '"') quoted = true;
    else if (c === "[" || c === "{") {
      if (++levels > MAX_CONFIG_LEVELS) return true;
    } else if (c === "]" || c === "}") levels--;
  }
  return false;
}

/** What a config nested past any chart is read as: a chart, so it is not covered or passed over in silence, that nothing can open. */
const UNREADABLE_CONFIG = "{}";

/**
 * The config a chart's config tag carries, or undefined for none or too much. One nested past any chart (ten seconds to parse at its
 * largest, and no `JSON.stringify` can write it) answers `UNREADABLE_CONFIG`. THE ONE READER of that tag's text: every site that
 * reads the config, or hands it to a caller that will parse it, goes through here.
 */
export function configTagValue(tag: { isNullObject: boolean; value: string }): string | undefined {
  const v = tagValue(tag);
  if (v === undefined || v.length > MAX_CONFIG_TAG_CHARS) return undefined;
  return nestedTooDeep(v) ? UNREADABLE_CONFIG : v;
}

/**
 * The longest an owner tag (`<anchor id>:<128-bit nonce as hex>`) or a draw tag (the nonce) may be. A real one is
 * well under a hundred characters; a longer one is not ours, is never compared, and leaves its part (or fails its
 * slide) closed, because a host sends the whole tag before its length can be seen.
 */
export const MAX_NONCE_TAG_CHARS = 256;

/**
 * What a draw tag holds: the nonce (a string), `null` when the host answered that there is none (no such tag, or an
 * empty one), `undefined` when it did not answer. One reader for the target's nonce and for the anchor proof.
 */
export function drawNonceOf(tag: { isNullObject: boolean; value: string } | undefined): string | null | undefined {
  const gone = loadedValue(() => tag?.isNullObject);
  if (gone === undefined) return undefined;
  if (gone) return null;
  const value = loadedValue(() => tag?.value);
  if (typeof value !== "string") return undefined;
  return value === "" ? null : value;
}

/** The `nonce` field of an edit target read from a shape's draw tag: only a usable nonce, and only under the cap. */
export function nonceField(draw: PowerPoint.Tag): { nonce?: string } {
  const n = drawNonceOf(draw);
  return typeof n === "string" && n.length <= MAX_NONCE_TAG_CHARS ? { nonce: n } : {};
}

/** The tags of one shape, queued for the next sync: the config, the parts list, the origin and the draw nonce. */
export interface ChartTags {
  config: PowerPoint.Tag;
  parts: PowerPoint.Tag;
  origin: PowerPoint.Tag;
  draw: PowerPoint.Tag;
}

/** The config tag's VALUE alone, queued: what a read that needs only a nested chart's title asks of a shape. */
export function configValueOf(shape: PowerPoint.Shape): { config: PowerPoint.Tag } {
  const config = shape.tags.getItemOrNullObject(CHART_TAG);
  config.load("value");
  return { config };
}

/**
 * Queue a shape's SSF Charts tags for reading (config, parts list, origin, draw nonce), all in the same sync: an update needs the
 * parts wherever it needs the config.
 */
export function chartTagsOf(shape: PowerPoint.Shape): ChartTags {
  const config = shape.tags.getItemOrNullObject(CHART_TAG);
  config.load("value");
  const parts = shape.tags.getItemOrNullObject(CHART_PARTS_TAG);
  parts.load("value");
  const origin = shape.tags.getItemOrNullObject(CHART_ORIGIN_TAG);
  origin.load("value");
  // The draw nonce rides the same sync. A real one is short but a hostile deck can make it 32 MiB, so it is charged to the budget
  // like the rest (see `EditTarget.nonce`).
  const draw = shape.tags.getItemOrNullObject(CHART_DRAW_TAG);
  draw.load("value");
  return { config, parts, origin, draw };
}

/**
 * Queue the config tag's KEY alone: presence, never the text. A tag may hold 32 MiB, and a deck from someone else
 * can carry one on every shape (a 32 MiB tag of repeated bytes is ~32 KB in a .pptx), so a sweep over many shapes
 * asks this of all of them and the values (`readChartTagValues`) of the ones that carry a config only.
 */
export function configKeyOf(shape: PowerPoint.Shape): PowerPoint.Tag {
  const config = shape.tags.getItemOrNullObject(CHART_TAG);
  config.load("key");
  return config;
}

/** What a key-only read found: true the tag is there, false it is not, undefined the host would not say. */
export function configPresent(key: { isNullObject: boolean }): boolean | undefined {
  const absent = loadedValue(() => key.isNullObject);
  return absent === undefined ? undefined : !absent;
}

/**
 * The most shapes whose tag VALUES one sync asks for. Value reads stop when the caller's budget closes, so a read transfers the
 * budget plus at most one batch: a larger batch overshoots more (4 shapes x four tags of 32 MiB is 512 MiB past the budget), a
 * smaller one costs another sync for ordinary charts, whose configs are kilobytes.
 */
export const TAG_VALUE_BATCH = 4;

/**
 * The most shapes one value sync asks for once the ramp has grown (a deck-scan page is 20 slides). The ramp starts at
 * `TAG_VALUE_BATCH`, multiplies by 4 after each batch that came back ordinary (at most `RAMP_SMALL_BYTES` a shape) and drops back at
 * the first batch that did not, so an ordinary deck takes a few value syncs while a hostile one is met at 4 shapes. A hostile deck
 * can still put ordinary shapes first and then 20 of 32 MiB tags: one ramped batch is bounded, not small.
 */
export const TAG_VALUE_BATCH_MAX = 20;
const RAMP_SMALL_BYTES = 128 * 1024;

/**
 * A run's running budget of tag text: what it may still receive, and the size its next value batch asks for
 * (the ramp, carried from one read to the next so a deck's later pages start where the earlier ones ended).
 */
export interface TagBudget {
  left: number;
  batch?: number;
  /** The most shapes one value sync asks for once the ramp has grown; `TAG_VALUE_BATCH_MAX` (the deck scan's) when absent. */
  max?: number;
  /** What a shape may bring back, in characters, and still count as ordinary for the ramp; `RAMP_SMALL_BYTES` when absent. */
  small?: number;
}

/** The length of every tag value of one shape's queued reads: what the host transferred for it. */
function transferred(tags: object): number {
  let n = 0;
  for (const tag of Object.values(tags) as PowerPoint.Tag[]) n += tagValue(tag)?.length ?? 0;
  return n;
}

/**
 * Charge a running budget what one shape's queued tag reads transferred: the length of EVERY tag of `tags`. A host
 * moves the whole value (up to 32 MiB) before this code can see its length, so a tag a reader then refuses (a parts
 * list past `MAX_PARTS_TAG_CHARS`, an origin past `MAX_ORIGIN_TAG_CHARS`) cost as much as one it keeps. False, with
 * the budget closed (`left` 0), when it does not fit.
 */
function chargeTransferred(budget: TagBudget, tags: object): boolean {
  const held = transferred(tags);
  if (held > budget.left) {
    budget.left = 0;
    return false;
  }
  budget.left -= held;
  return true;
}

/**
 * The tag values of the shapes that carry a config, a batch per sync, in order, until `take` says stop. `take(i, tags)` is handed the
 * values of `carriers[i]` and answers whether to go on; the rest of a batch is dropped after the first stop. Returns how many
 * carriers were never handed to `take`. `batch` is how many shapes one sync asks for (1 for a read that wants only the first chart),
 * `ask` queues what is read of each shape (all four tags by default), and `sync` is the caller's own so each read keeps its deadline
 * and trace.
 *
 * The budget charges EVERYTHING transferred, not the config alone: `budget.left` is what the whole run may still receive, and each
 * shape is charged the length of EVERY tag value its batch brought (a shape with an empty config included), because the host moves a
 * whole value before this code can see its length. A shape that does not fit closes the budget and is not handed to `take`; it and
 * every carrier after it is counted in the return, so what a read holds is a prefix of what it was given and what it transfers is the
 * budget plus at most one batch. (Charging only the config let 60 shapes with a tiny config and 32 MiB parts and origin tags move
 * 3,840 MiB against a 64 MiB budget.)
 */
export async function readChartTagValues<T extends object = ChartTags>(
  carriers: PowerPoint.Shape[],
  sync: () => Promise<void>,
  take: (index: number, tags: T) => boolean,
  batch?: number,
  ask: (shape: PowerPoint.Shape) => T = chartTagsOf as unknown as (shape: PowerPoint.Shape) => T,
  budget?: TagBudget,
): Promise<number> {
  // An explicit `batch` is a fixed size; none, with a budget, is the run's ramp (`TagBudget.batch`).
  const ramp = batch === undefined && budget !== undefined;
  const ceiling = budget?.max ?? TAG_VALUE_BATCH_MAX;
  const small = budget?.small ?? RAMP_SMALL_BYTES;
  let size = batch ?? budget?.batch ?? TAG_VALUE_BATCH;
  let at = 0;
  while (at < carriers.length) {
    const asked = carriers.slice(at, at + size).map((s) => ask(s));
    await sync();
    let go = true;
    let taken = at;
    let spent = 0;
    for (const tags of asked) {
      spent += transferred(tags);
      if (go && budget) go = chargeTransferred(budget, tags);
      if (go) go = take(taken++, tags);
      for (const tag of Object.values(tags)) untrack(tag);
    }
    if (!go) return carriers.length - taken;
    at += asked.length;
    // Grow while what came back was ordinary (kilobytes a shape); fall back to the safe size at the first big one.
    if (ramp)
      size = budget.batch =
        spent <= asked.length * small ? Math.min(ceiling, size * 4) : Math.min(ceiling, TAG_VALUE_BATCH);
  }
  return 0;
}

/**
 * The most part ids a parts tag may carry, and the most characters it may take. The engine can emit up to ~3.1 million nodes, but no
 * slide holds that many shapes (a 100 x 100 heatmap is already 10,000 ungrouped), so 131,072 bounds what a slide can really carry. A
 * tag over either bound is not a chart's own list: the update redraws the anchor alone and leaves the parts (a visible stray, never a
 * wrong delete). The CHARACTER bound is applied to the raw string BEFORE JSON.parse, since the parse and the Set cost memory and time
 * in proportion to the tag (a 45 MB tag: five seconds and 600 MB). 16 characters per id (quotes, comma, up to 13 digits) times
 * 131,072 is 2 MiB.
 */
export const MAX_PART_IDS = 131072;
export const MAX_PARTS_TAG_CHARS = MAX_PART_IDS * 16;
export const MAX_PART_ID_LENGTH = 64;

/**
 * Could this text be a flat array of strings: an opening bracket first and no
 * other bracket or brace anywhere? A host id is a short token, so a real list
 * has neither, and 2 MiB of nested `[` is refused here by two native scans
 * rather than recursed into by JSON.parse.
 */
function isFlatList(raw: string): boolean {
  return raw.trimStart().startsWith("[") && raw.indexOf("[", raw.indexOf("[") + 1) === -1 && raw.indexOf("{") === -1;
}

/**
 * The most config text, in characters, one read of many shapes keeps. Each chart's config tag may be `MAX_CONFIG_TAG_CHARS` (32 MiB),
 * so without a total a read held every one it took (twenty charts of about 30 MiB: 629 MB). Charts are taken in order until the next
 * would pass it; that one and EVERY chart after it, however small, are left out and counted as over budget. A shape is charged
 * everything its read transferred, since the config text and parts list are held and parsed too. 64 MiB is two of the largest charts
 * and thousands of ordinary ones.
 *
 * The ONE budget of the deck scan (`listChartsInDeck`) and the selection read (`listChartsInSelection`), both through
 * `readChartTagValues`.
 */
export const DECK_SCAN_CONFIG_BUDGET = 64 * 1024 * 1024;

/**
 * The sibling shape ids a parts tag carries, or undefined for anything else. Parsed defensively: a shape tag is editable in the host
 * and survives a copy into another deck, so a malformed one must degrade to "no siblings", never throw inside the update's first
 * sync. `anchorId` is the shape the tag is on.
 */
export function partIdsOf(parts: PowerPoint.Tag, anchorId?: string): string[] | undefined {
  const raw = tagValue(parts);
  if (!raw || raw.length > MAX_PARTS_TAG_CHARS || !isFlatList(raw)) return undefined;
  try {
    const ids: unknown = JSON.parse(raw);
    if (!Array.isArray(ids)) return undefined;
    // Bounded: the list may come from a deck we did not write and is compared against every shape on the slide. Each id once, and
    // never the anchor's own: a listed id is a shape to delete or write to, and the anchor must survive its list.
    const ok = [
      ...new Set(
        ids
          .slice(0, MAX_PART_IDS)
          .filter(
            (id): id is string =>
              typeof id === "string" && id.length > 0 && id.length <= MAX_PART_ID_LENGTH && id !== anchorId,
          ),
      ),
    ];
    return ok.length ? ok : undefined;
  } catch {
    return undefined;
  }
}

/** The most characters an origin tag may take: a real one is four numbers (about 50 characters; under 100 at the longest), so 256 has margin and a longer one is not an origin. */
export const MAX_ORIGIN_TAG_CHARS = 256;

/** Twice the largest slide PowerPoint allows (56 in = 4032 pt). */
export const MAX_ORIGIN = 8064;

/** The frame origin a chart recorded, or undefined for anything else. Parsed as defensively as `partIdsOf`: a malformed or foreign tag degrades to "no recorded origin" (the shape position), never throws inside a sync. */
export function originOf(origin: PowerPoint.Tag): EditTarget["origin"] {
  const raw = tagValue(origin);
  if (!raw || raw.length > MAX_ORIGIN_TAG_CHARS) return undefined;
  try {
    const v: unknown = JSON.parse(raw);
    // [originLeft, originTop, anchorLeft, anchorTop]. All four or nothing: without
    // the anchor an update cannot tell "untouched" from "the user dragged it",
    // so a partial tag falls back to the shape's own position.
    if (!Array.isArray(v) || v.length < 4) return undefined;
    const [left, top, anchorLeft, anchorTop] = v;
    if (![left, top, anchorLeft, anchorTop].every((n) => typeof n === "number" && Number.isFinite(n))) return undefined;
    // A position no slide can hold is a forged tag, not a drag: reject it and
    // the update falls back to the shape's own position.
    if (![left, top, anchorLeft, anchorTop].every((n) => Math.abs(n) <= MAX_ORIGIN)) return undefined;
    return { left, top, anchorLeft, anchorTop };
  } catch {
    return undefined;
  }
}

/**
 * Whether a tag read answered at all. `tagValue` collapses "no such tag" and "the host would not say" into undefined, which is right
 * for callers that only want a config but wrong for COUNTING: a scan that cannot tell a non-chart from a shape nobody could ask about
 * cannot report its own completeness.
 */
export function tagAnswered(tag: { isNullObject: boolean; value: string }): boolean {
  return loadedValue(() => tag.isNullObject) !== undefined;
}

/** Whether the host calls this shape a group. Case-folded: `ShapeType` spells it `group`. */
export function isGroupShape(shape: PowerPoint.Shape): boolean {
  return String(loadedValue(() => (shape as unknown as { type?: string }).type) ?? "").toLowerCase() === "group";
}

/**
 * A slide placeholder, which a sweep over every shape on a slide must not address again. office-js#6237: on PowerPoint for the web, a
 * slide with a header/footer DATE placeholder lists it in `slide.shapes.load()`, then rejects ANY later call addressed to it (a tag
 * read, a load) with `InvalidParam passed to GetItem(id)`, because Office.js re-addresses a collection item as `shapes.getItem(id)`,
 * and the whole sync goes with it. Header & Footer's "Apply to All" puts one on every slide.
 *
 * Skipping every placeholder, not only the date one, is safe for a sweep for what this add-in drew, because it never tags a
 * placeholder: every tag it writes goes onto a shape it drew (a picture chart is a geometric shape with an image fill). A sweep that
 * guards against a HOSTILE deck still has to count their tags (`readPlaceholderDraws` in `parts-named.ts` reads each one apart, so a
 * rejection costs only that read).
 */
export function isPlaceholderShape(shape: PowerPoint.Shape): boolean {
  return String(loadedValue(() => (shape as unknown as { type?: string }).type) ?? "").toLowerCase() === "placeholder";
}

/**
 * Page furniture by NAME: the date, footer, slide-number and header placeholders. A host lists the name with the shape (no call is
 * addressed to it), so this is knowable where the placeholder's own format is not (the web's date placeholder rejects that read: see
 * `isPlaceholderShape`). ONLY THE WHOLE DEFAULT NAME COUNTS: PowerPoint's own "Date Placeholder 3", "Footer Placeholder 4", "Slide
 * Number Placeholder 5", "Header Placeholder 2" and the Danish "Pladsholder til dato 3", "... til sidefod 4", "... til diasnummer 5",
 * each ending in the number PowerPoint gives it. A prefix match skipped a readable placeholder a deck names "Footer notes" holding a
 * chart's nonce, so the chart's old parts were deleted under a nonce holder. Any other name is asked like any placeholder, and a
 * refuser among them is found by the bisect in `parts-named.ts`. A name is the deck's to set: a hint about cost, never proof.
 */
const FURNITURE_NAME =
  /^(?:(?:Date|Footer|Slide Number|Header) Placeholder|Pladsholder til (?:dato|sidefod|diasnummer)) \d+$/i;

/** True when the shape is a placeholder whose name says it is page furniture. */
export function isFurniturePlaceholder(shape: PowerPoint.Shape): boolean {
  return isPlaceholderShape(shape) && FURNITURE_NAME.test(String(loadedValue(() => shape.name) ?? ""));
}

/**
 * Name `groupAndTagAll` and `rescueGroupAndTag` give the chart's group shape. STILL "PowerChart" after the rename, deliberately:
 * this is a LOOKUP KEY (`shapes.items.find(sh => sh.name === GROUP_NAME)` finds a chart already on a slide, here and in `ooxml.ts`),
 * so renaming it stops the add-in recognising every chart it has inserted (see `CHART_TAG`). Every writer goes through this
 * constant, so the name we write and the name we search for exist once.
 */
export const GROUP_NAME = "PowerChart";
