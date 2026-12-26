/**
 * The tag keys a drawn chart carries and the readers of them, plus the group name and the shape-kind predicates every reader shares.
 */
import { loadedValue, tagValue, untrack } from "./office-proxy-read";
import type { EditTarget } from "./render-types";

/**
 * Tag key under which the chart's serialized config is persisted.
 *
 * THE `POWERCHART_` PREFIX STAYS, and this is not an oversight left over from
 * the rename to SSF Charts on 2026-08-27. Every one of these strings is written
 * INTO THE USER'S DECK and read back to recognise a chart as ours. Rename one
 * and every chart inserted by every earlier build stops being found: the tag is
 * still on the shape, the add-in no longer asks for it, and re-editability —
 * the thing this product is for — breaks silently in decks nobody has open.
 *
 * The same applies to `GROUP_NAME`, to `NOT_COMPLETE_NAME`, and to the
 * manifest's `<Id>` GUID, each of which carries its own note. A display string
 * can be renamed freely; a key written into someone else's file cannot.
 *
 * If these ever DO need to change, the change is a migration — read both names
 * for a release or two, write only the new one — not a find-and-replace.
 */
export const CHART_TAG = "POWERCHART_CONFIG";

/**
 * Tag key under which an UNGROUPED chart records its other shapes' ids.
 *
 * A grouped chart is one shape, so deleting the tagged shape deletes the chart.
 * Without grouping (PowerPoint on the web, or an addGroup the host refuses) the
 * config tag can only sit on ONE of the chart's shapes — and an in-place update
 * that deletes just that one leaves the other twelve on the slide, underneath
 * the redraw, so the slide gains a whole chart's worth of orphans on every edit.
 * The tagged shape therefore also carries its siblings' ids: the group the host
 * would not make, written down. Absent on a grouped chart, and absent on charts
 * inserted before this existed — both fall back to deleting the tagged shape.
 */
export const CHART_PARTS_TAG = "POWERCHART_PARTS";

/**
 * Tag key under which every PART of an ungrouped chart records which chart drew it:
 * the id of that chart's anchor (the shape that carries its config and parts tags)
 * and the anchor's DRAW NONCE, `<anchorId>:<nonce>`.
 *
 * The parts list is the one tag a deck we did not write can forge, because it sits
 * on the forger's own shape and names whatever ids it likes. This one sits on the
 * VICTIM's shapes, which a forger cannot write, and it says who drew them. Update
 * deletes a listed part only when this tag equals the anchor id AND the anchor's
 * current `CHART_DRAW_TAG` (`parts-named.ts`). The id alone was not enough: an id
 * is freed when a shape is deleted, and a Ctrl+D copy keeps naming the deleted
 * original, so a chart that landed on the freed id owned the copy's parts. The nonce
 * is random per draw and sits on the anchor, so a chart that merely holds the id does
 * not hold it. A Ctrl+D copy gets a new anchor id and copies every tag verbatim, so the
 * copy's parts name the original and the copy deletes none of the original's parts.
 * Written by `owner-tags.ts` after the config tag has committed and the anchor's id
 * is known; a part without it was drawn by an older build, or its write was refused,
 * and falls back to the older rules.
 */
export const CHART_OWNER_TAG = "POWERCHART_OWNER";

/**
 * Tag key under which a chart's anchor holds the random nonce of the draw that made
 * its parts: written before any part is tagged (`owner-tags.ts`), never copied into
 * a part, and new for every anchor (a redraw makes a new anchor). It is the half of an
 * owner tag that an id reused by another shape cannot supply. See `CHART_OWNER_TAG`.
 * A chart with no parts to tag (grouped, a picture) gets one too, written in its config
 * tag's sync (`group-tag.ts`), because it is also what the edit target remembers
 * (`EditTarget.nonce`) and `anchor-proof.ts` checks against the shape under its id.
 */
export const CHART_DRAW_TAG = "POWERCHART_DRAW";

/**
 * Tag key under which a chart records the FRAME ORIGIN it was drawn at.
 *
 * An in-place update re-renders the scene at an origin, and the only origin it
 * had was the tagged shape's `left`/`top` — which is not the frame origin. For a
 * grouped chart that is the group's bounding box, i.e. the frame origin plus the
 * scene's ink offset; ungrouped it is whatever `created[0]` happens to be. Either
 * way, feeding it back as the frame origin shifts the chart by that offset, and
 * the shift COMPOUNDS: every Same Scale run or select-and-update cycle moved the
 * chart again (measured: +8pt per cycle grouped, +285pt ungrouped — off the slide
 * in one run on the web host).
 *
 * Writing the origin down makes the update idempotent: re-rendering lands the
 * chart exactly where it already was. Absent on charts inserted before this
 * existed, which fall back to the old shape-position behaviour.
 */
export const CHART_ORIGIN_TAG = "POWERCHART_ORIGIN";

/*
 * THE TAG ANCHOR IS `created[0]`, AND MOVING IT TO THE LAST SHAPE WAS TRIED AND
 * MEASURED AT NO EFFECT. Recorded here because the reasoning is good enough that
 * somebody will have it again — it took four rounds and a host probe to build.
 *
 * The theory: the tag write goes through the handle that DREW the shape, and
 * this host refuses such a handle once a `load()` has resolved it into
 * `shapes.getItem(id)`. The draw loop loaded every shape's id as it went, the
 * anchor included, several batches before the write. So `tagAnchorIndex` moved
 * the anchor to the LAST shape drawn and ran the draw loop's `load("id")` one
 * shape behind, leaving exactly that shape unresolved. Four measured facts
 * supported it and none of them were guesses:
 *
 *   survives-8                                    an unresolved creation handle keeps taking
 *                                                 writes for at least eight syncs
 *   tag-through-refetched-shape: no-id            there is no id to re-fetch a fresh shape by
 *   collection-read-poisons-the-creation-handle:  the pre-grouping re-read does NOT resolve it,
 *     yes                                         so holding one load back is enough
 *   from: created×1, four rounds running          production's failures all went through it
 *
 * **It changed nothing on the host it was built for** — five rounds across four
 * builds, with zero within-build spread, run as same-build pairs so the noise
 * floor was known. It shipped a deferred id load in the draw loop and a
 * contiguity deduction in the pre-grouping matcher for a difference this host
 * does not pay.
 *
 * What the archive says instead, and why this was aimed a level too low:
 * **grouping is what saves a config, not the tag handle** — grouped charts lose
 * it 2% of the time, ungrouped ones 66%. The anchor only ever affected the
 * ungrouped fallback, i.e. the path a chart takes once it has already lost. See
 * `docs/BACKLOG.md`; the fake still models the refusal
 * (`refuseTagWritesOnResolvedProxy`), so a future attempt has its reproduction
 * waiting.
 */

/**
 * A fingerprint of the scene this chart was DRAWN from.
 *
 * Read by the in-place update to decide whether the scene it rebuilds from the
 * stored config is the one actually on the slide. See `sceneFingerprint` — an
 * update that skipped unchanged nodes without this check would leave a chart
 * drawn by an older engine stale forever, where redraw-everything repairs it.
 *
 * Its own tag rather than a field inside the config, because the config is a
 * document the user edits, exports and pastes between decks; a rendering detail
 * has no business in it. A chart without this tag simply takes the redraw.
 */
export const CHART_SCENE_TAG = "POWERCHART_SCENE";

/**
 * Slide-level tag written on every demo-deck slide at creation time — a JSON
 * envelope carrying the item's title so a blank readback can NAME the missing
 * chart instead of just its 1-based deck position. Requires PowerPointApi 1.3;
 * a host without slide tags silently skips it and blanks stay position-only.
 * Not read by the update path — this exists purely for regression self-check.
 */
export const DEMO_SLOT_TAG = "POWERCHART_DEMO_SLOT";

/**
 * The most CHARACTERS a config tag may hold (UTF-16 code units, what `string.length` counts, not UTF-8 bytes), checked before
 * anything parses it.
 *
 * The largest config the engine accepts is 4096 categories x 256 series
 * (`MAX_CATEGORIES` x `MAX_SERIES` in core/chart.ts), 1,048,576 numbers. The
 * longest a finite double prints is 24 characters (-1.7976931348623157e+308)
 * plus its comma, 25 bytes, so the values alone are at most 26.2 MB; labels,
 * series names and options sit in the margin up to 32 MiB. A real config is
 * hundreds of bytes to a few megabytes. A tag over this is a tag nobody wrote
 * with the pane: it reads as no config (not a chart) and is never parsed.
 */
export const MAX_CONFIG_TAG_CHARS = 32 * 1024 * 1024;

/** Levels of lists and objects inside one another in a chart's config; a real one has five or six. */
export const MAX_CONFIG_LEVELS = 32;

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
 * The config a chart's config tag carries, or undefined for none or too much. One nested past any chart takes ten seconds to
 * parse at its largest, and no `JSON.stringify` can write it back: it answers `UNREADABLE_CONFIG`.
 * THE ONE READER of that tag's text: every site that reads the config, or hands
 * it to a caller that will parse it, goes through here.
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
 * Queue a shape's SSF Charts tags for reading: the config, and the sibling ids
 * an ungrouped chart carries alongside it. Both in the same sync — an update
 * needs the parts wherever it needs the config, and a second round-trip per
 * scan is exactly what the batching elsewhere in this file exists to avoid.
 */
export function chartTagsOf(shape: PowerPoint.Shape): ChartTags {
  const config = shape.tags.getItemOrNullObject(CHART_TAG);
  config.load("value");
  const parts = shape.tags.getItemOrNullObject(CHART_PARTS_TAG);
  parts.load("value");
  const origin = shape.tags.getItemOrNullObject(CHART_ORIGIN_TAG);
  origin.load("value");
  // The draw nonce rides the same sync (a real one is short, but a hostile deck can make it 32 MiB, so it is charged to the budget like the rest): see `EditTarget.nonce`.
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
 * The most shapes whose tag VALUES one sync asks for. The value reads stop when the caller's budget closes, so what
 * a read transfers is the budget plus at most one batch; a larger batch is a larger overshoot (4 shapes x the four
 * tags of 32 MiB, config, parts, origin and draw: 512 MiB past the budget), a smaller one is another sync for a selection of ordinary charts, whose configs are kilobytes.
 */
export const TAG_VALUE_BATCH = 4;

/**
 * The most shapes one value sync asks for once the ramp has grown (a page of the deck scan is 20 slides). The ramp
 * starts at `TAG_VALUE_BATCH`, multiplies by 4 after each batch that came back ordinary (at most `RAMP_SMALL_BYTES`
 * a shape: a real config and parts list are kilobytes) and drops back to `TAG_VALUE_BATCH` at the first batch
 * that did not, so an ordinary deck of hundreds of charts takes a few value syncs where a fixed 4 took a
 * sync per four charts, while a hostile deck is met at 4 shapes and closes the budget there. What a hostile deck
 * can still do is put ordinary shapes first and then 20 of 32 MiB tags: one ramped batch is bounded, not small.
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
 * The tag values of the shapes that carry a config, a batch per sync, in order, until `take` says stop.
 *
 * `take(i, tags)` is handed the values of `carriers[i]` and answers whether to go on; a batch that was asked for is
 * taken in order and the rest of it is dropped after the first stop. Returns how many carriers were never handed to
 * `take`, so the caller can count them (a charge that closed its budget, or a first chart that was found) without
 * having transferred them. `batch` is how many shapes one sync asks for (a read that wants only the first chart passes 1) and `ask` queues what is read of each shape (all four tags by default: config, parts, origin and draw). `sync` is the caller's own, so each read keeps the deadline and the trace it already has.
 *
 * THE BUDGET CHARGES EVERYTHING TRANSFERRED, not the config alone. `budget.left` is what the whole run (a deck, a
 * selection) may still receive, and each shape is charged the length of EVERY tag value its batch brought: config,
 * parts list and origin, a shape with an empty config included. A shape that does not fit closes the budget
 * (`left` is 0) and is not handed to `take`; it and every carrier after it is counted in the return, so what a read
 * holds is a prefix of what it was given and what it transfers is the budget plus at most one batch. Only a chart's
 * config (and a parts list under 2 MiB) used to be charged: 60 shapes with a tiny config and 32 MiB parts and origin
 * tags moved 3,840 MiB for a 64 MiB budget.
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
 * The most part ids a parts tag may carry, and the most characters it may take.
 *
 * The engine can EMIT up to ~3.1 million nodes (a 4096 x 256 line chart; a
 * 4096 x 256 stacked chart is 1,048,581), but no slide holds that many shapes:
 * PowerPoint stops being usable orders of magnitude sooner, and a 100 x 100
 * heatmap is already 10,000 ungrouped shapes. 131,072 is thirteen times that
 * and is the bound on what a slide can really carry. A tag over either bound is
 * not a chart's own list, and the update then redraws the anchor alone and
 * leaves the parts where they are (a visible stray, never a wrong delete).
 *
 * The CHARACTER bound is applied to the raw string BEFORE JSON.parse, because the
 * parse and the Set cost memory and time in proportion to what the tag says
 * (a 45 MB tag: five seconds and 600 MB). Host ids are short integers; 16 characters
 * per id (quotes, comma, up to 13 digits) times 131,072 is 2 MiB.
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
 * The most config text, in characters, one read of many shapes keeps. Each chart's config tag may be
 * `MAX_CONFIG_TAG_CHARS` (32 MiB) and a deck or a selection may hold many, so without a total the read
 * held every one it took (twenty charts of about 30 MiB: 629 MB). Charts are taken in order until the next
 * would pass it; that one and EVERY chart after it, however small, are left out and counted as over budget.
 * A shape is charged EVERYTHING its read transferred (config, parts list and origin), the config text and the parts list because they are held and parsed too. 64 MiB is two of the largest
 * charts a tag can hold and thousands of ordinary ones (a real config is a few kilobytes).
 *
 * THE ONE BUDGET of the deck scan (`listChartsInDeck`) and of the selection read (`listChartsInSelection`),
 * both through the budget `readChartTagValues` charges: the selection read had none, and Same Scale on six 31 MiB shapes parsed
 * them all (9.6 s, 946 MB) where the deck-wide read refused at once.
 */
export const DECK_SCAN_CONFIG_BUDGET = 64 * 1024 * 1024;

/**
 * The sibling shape ids a parts tag carries, or undefined for anything else.
 *
 * Parsed defensively although we wrote it: a shape tag is editable in the host,
 * survives a copy into another deck, and reaches this code from a file we did
 * not author — a malformed one must degrade to "no siblings", never throw
 * inside the update's first sync. `anchorId` is the shape the tag is on.
 */
export function partIdsOf(parts: PowerPoint.Tag, anchorId?: string): string[] | undefined {
  const raw = tagValue(parts);
  if (!raw || raw.length > MAX_PARTS_TAG_CHARS || !isFlatList(raw)) return undefined;
  try {
    const ids: unknown = JSON.parse(raw);
    if (!Array.isArray(ids)) return undefined;
    // Bounded: the list is read from a deck we may not have written, and it is
    // compared against every shape on the slide.
    // Each id once, and never the anchor's own: a listed id is a shape to delete
    // or write to, and the anchor is the one shape that must survive its list.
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

/**
 * The most characters an origin tag may take. A real one is four numbers
 * (`[1234.56789,1234.56789,1234.56789,1234.56789]`, about 50 characters; the longest
 * four a finite pair of doubles can print is under 100), so 256 has margin and
 * a longer one is not an origin.
 */
export const MAX_ORIGIN_TAG_CHARS = 256;

/** Twice the largest slide PowerPoint allows (56 in = 4032 pt). */
export const MAX_ORIGIN = 8064;

/**
 * The frame origin a chart recorded, or undefined for anything else. Parsed as
 * defensively as partIdsOf: a shape tag is editable in the host and can arrive
 * from a deck we did not author, so a malformed one must degrade to "no recorded
 * origin" (falling back to the shape position), never throw inside a sync.
 */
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
 * Which of the three answers a tag read actually gave.
 *
 * `tagValue` collapses "the host says there is no such tag" and "the host would
 * not say" into `undefined`, which is right for its callers — either way there
 * is no config to read. It is wrong for COUNTING: a shape that is genuinely not
 * a chart and a shape nobody could ask about are the same answer there, and a
 * scan that cannot tell them apart cannot report its own completeness.
 */
export function tagAnswered(tag: { isNullObject: boolean; value: string }): boolean {
  return loadedValue(() => tag.isNullObject) !== undefined;
}

/** Whether the host calls this shape a group. Case-folded: `ShapeType` spells it `group`. */
export function isGroupShape(shape: PowerPoint.Shape): boolean {
  return String(loadedValue(() => (shape as unknown as { type?: string }).type) ?? "").toLowerCase() === "group";
}

/**
 * A slide placeholder, which a sweep over every shape on a slide must not
 * address again.
 *
 * office-js#6237 (open; Microsoft said on 2026-08-31 that its owner has left):
 * on PowerPoint for the web, a slide carrying a header/footer DATE placeholder
 * lists it in `slide.shapes.load()` like any shape, and then rejects ANY later
 * call addressed to it (a tag read, a load) with `InvalidParam passed to
 * GetItem(id)`, because Office.js re-addresses a collection item as
 * `shapes.getItem(id)` and the host will not resolve that one. The whole sync
 * goes with it. Header & Footer's "Apply to All" puts one on every slide.
 *
 * Skipping every placeholder, not only the date one, is safe for a sweep that looks for what
 * this add-in drew, because it never tags a placeholder (a sweep that guards against what a
 * HOSTILE deck holds still has to count their tags: `readPlaceholderDraws` in `parts-named.ts`
 * reads the draw tag of each one apart, so a rejection costs only that read): every tag it writes goes onto a shape it
 * drew (addGeometricShape, addTextBox, addLine, addGroup), and a picture chart
 * is a geometric shape with an image fill. The type is in every spec these
 * sweeps load, so the test costs nothing.
 */
export function isPlaceholderShape(shape: PowerPoint.Shape): boolean {
  return String(loadedValue(() => (shape as unknown as { type?: string }).type) ?? "").toLowerCase() === "placeholder";
}

/**
 * Page furniture by NAME: the date, footer, slide-number and header placeholders. A host lists the
 * name with the shape (no call is addressed to the shape), so this is knowable where the
 * placeholder's own format is not: the web's date placeholder rejects that read as it rejects a tag
 * read (`isPlaceholderShape`). ONLY THE WHOLE DEFAULT NAME COUNTS: PowerPoint's own "Date Placeholder 3",
 * "Footer Placeholder 4", "Slide Number Placeholder 5", "Header Placeholder 2" and the Danish "Pladsholder
 * til dato 3", "... til sidefod 4", "... til diasnummer 5", each ending in the number PowerPoint gives it.
 * It was a prefix match, and a readable placeholder a deck names "Footer notes" or "Header image" holding a
 * chart's nonce was never read, so the chart's old parts were deleted under a nonce holder. Any other name
 * is asked like any placeholder, and a refuser among them is found by the bisect in `parts-named.ts` (a
 * deck in another language pays that bisect once per distinct name). A name is the deck's to set, so this
 * is a hint about cost and never a proof of anything else.
 */
const FURNITURE_NAME =
  /^(?:(?:Date|Footer|Slide Number|Header) Placeholder|Pladsholder til (?:dato|sidefod|diasnummer)) \d+$/i;

/** True when the shape is a placeholder whose name says it is page furniture. */
export function isFurniturePlaceholder(shape: PowerPoint.Shape): boolean {
  return isPlaceholderShape(shape) && FURNITURE_NAME.test(String(loadedValue(() => shape.name) ?? ""));
}

/**
 * Name `groupAndTagAll` and `rescueGroupAndTag` give the chart's group shape.
 *
 * STILL "PowerChart" AFTER THE RENAME, deliberately. This looks like a display
 * string and is a LOOKUP KEY: `shapes.items.find(sh => sh.name === GROUP_NAME)`
 * is how a chart already on a slide is found again, here and in `ooxml.ts`.
 * Rename it and the add-in stops recognising every chart it has ever inserted.
 * See `CHART_TAG` for the full note.
 *
 * EVERY WRITER GOES THROUGH THIS CONSTANT. Three sites used to assign the
 * literal `"PowerChart"` instead — `group.name` twice and `shape.name` for the
 * picture path. They were correct only because the strings happened to match,
 * which is the same duplication that let the scratch-slide `why` formula drift
 * apart from its twin and file 27% of replacements as `unrecorded`. A name that
 * must equal the name we search for should exist once.
 */
export const GROUP_NAME = "PowerChart";
