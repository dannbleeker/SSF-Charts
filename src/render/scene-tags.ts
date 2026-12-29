/**
 * Reading the scene fingerprint tags of the charts an update is about to rewrite.
 *
 * A fingerprint is `sceneFingerprint`'s answer: a 32-bit hash in base 36, seven characters at most. The update asked
 * for its VALUE of every chart in the sync that resolves the shapes, and a 32 MiB tag of repeated bytes is ~32 KB in
 * a .pptx: twenty charts carrying one asked the host for 640 MiB to learn that the fingerprint did not match. Now
 * that sync asks the tag's KEY only, and the text of the ones that are there follows in batches under a budget a
 * real run does not come near (`SCENE_READ_BUDGET`): the first batch is `SCENE_FIRST_BATCH` charts and grows while the
 * fingerprints are as short as they are, and a chart the budget closed on, or whose tag is longer than a fingerprint
 * can be, is read as carrying none: it is redrawn, which is the path that was always correct (`tryInPlaceUpdate`).
 */
import { CHART_SCENE_TAG, readChartTagValues, type TagBudget } from "./chart-tags";
import { loadedValue, tagValue } from "./office-proxy-read";

/**
 * What an in-place write puts after the fingerprint with its first shapes, and the write of its tags takes away. A chart that still has
 * it was left part-way by a write that never finished: its shapes are not the stored config's, whatever they say.
 */
const BEGUN = "~";
/** Where one shape of a chart stands in its frame: its place in the scene, its corner and its size. */
export interface Spot {
  k: number;
  x: number;
  y: number;
  w: number;
  h: number;
}
/** `spot` is a shape written with the mark, by which the chart's frame can be read off the slide (`begun-frame.ts`). */
export const begunTag = (fingerprint: string, spot?: Spot): string =>
  fingerprint +
  BEGUN +
  (spot ? [spot.k, ...[spot.x, spot.y, spot.w, spot.h].map((v) => Math.round(v * 100) / 100)].join() : "");
export const isBegun = (tag: string | undefined): boolean => !!tag?.includes(BEGUN);
/** The shape the mark names; undefined when it names none, or says something no write of ours says. */
export function spotIn(tag: string): Spot | undefined {
  const [k, x, y, w, h, ...more] = tag
    .slice(tag.indexOf(BEGUN) + BEGUN.length)
    .split(",")
    .map((v) => (/^-?\d{1,6}(\.\d{1,2})?$/.test(v) ? Number(v) : NaN));
  if (more.length || ![k, x, y, w, h].every((v) => Number.isFinite(v)) || !Number.isInteger(k) || k < 0)
    return undefined;
  return { k, x, y, w, h };
}
/** The fingerprint of the scene the chart was drawn from, begun or not. */
export const fingerprintIn = (tag: string): string => (isBegun(tag) ? tag.slice(0, tag.indexOf(BEGUN)) : tag);

/** The same of a tag as it was read off a shape. Every reader that compares it with a scene's takes it from here, or a begun chart has none. */
export const storedFingerprint = (tag: PowerPoint.Tag | undefined): string | undefined => {
  const text = tag && tagValue(tag);
  return text && fingerprintIn(text);
};

/** The longest a scene fingerprint can be (32 bits in base 36 is 7, and the mark of `begunTag`); anything longer is not one. */
const MAX_SCENE_TAG_CHARS = 64;

/** The most scene text, in characters, one update reads: a real fingerprint is 7, so this is thousands of charts. */
export const SCENE_READ_BUDGET = 64 * 1024;

/** The charts whose fingerprint text the first sync asks for: two 32 MiB tags are the most a hostile deck gets in it. */
export const SCENE_FIRST_BATCH = 2;

/**
 * The most charts one scene sync asks for once the ramp has grown. The budget is 64 KiB and a fingerprint is seven
 * characters, so a hostile deck is met at `SCENE_FIRST_BATCH`; a ceiling of 20 (the deck scan's) only raised what one
 * sync can move (20 of 32 MiB tags: 640 MiB). At 4, fifty charts still read in a dozen syncs and one sync moves 128 MiB.
 */
export const SCENE_BATCH_MAX = 4;

/** The tags whose text was asked for with their key (the first `SCENE_FIRST_BATCH` of an update), in the same sync. */
const textAsked = new WeakSet<PowerPoint.Tag>();

/**
 * Queue the scene tag of a shape: its KEY (whether the chart carries a fingerprint) and, for the first
 * `SCENE_FIRST_BATCH` charts of an update (`withText`), its text too, in the sync that was already resolving the
 * shape, so an update of one or two charts costs no sync for it. The rest are read by `readSceneTags`.
 */
export function sceneKeyOf(shape: PowerPoint.Shape, withText: boolean): PowerPoint.Tag {
  const tag = shape.tags.getItemOrNullObject(CHART_SCENE_TAG);
  tag.load(withText ? "key,value" : "key");
  if (withText) textAsked.add(tag);
  return tag;
}

/**
 * Read the fingerprint text of every entry whose key sync found one; the others are set to read as no fingerprint.
 * `sync` is the caller's own, so the read keeps its deadline.
 */
export async function readSceneTags(
  entries: { old: PowerPoint.Shape; wasScene: PowerPoint.Tag | undefined }[],
  sync: () => Promise<void>,
): Promise<void> {
  const carriers = entries.filter((e) => e.wasScene && loadedValue(() => e.wasScene!.isNullObject) === false);
  for (const e of entries) if (!carriers.includes(e)) e.wasScene = undefined;
  // A batch is ordinary when its fingerprints are (`MAX_SCENE_TAG_CHARS` each), not at the deck scan's 128 KiB a shape.
  const budget: TagBudget = {
    left: SCENE_READ_BUDGET,
    batch: SCENE_FIRST_BATCH,
    max: SCENE_BATCH_MAX,
    small: MAX_SCENE_TAG_CHARS,
  };
  // What the resolve sync already brought is charged first; ordinary text earns the later batches a larger start.
  const early = carriers.filter((e) => textAsked.has(e.wasScene!));
  let earlyBytes = 0;
  for (const e of early) {
    const n = tagValue(e.wasScene!)?.length ?? 0;
    earlyBytes += n;
    if (n > MAX_SCENE_TAG_CHARS) e.wasScene = undefined;
  }
  budget.left -= earlyBytes;
  if (early.length && earlyBytes <= early.length * MAX_SCENE_TAG_CHARS) budget.batch = SCENE_BATCH_MAX;
  const later = carriers.filter((e) => !early.includes(e));
  const byShape = new Map(later.map((e) => [e.old, e]));
  const read = new Set<(typeof carriers)[number]>(early);
  if (budget.left <= 0) later.length = 0;
  await readChartTagValues<{ scene: PowerPoint.Tag }>(
    later.map((e) => e.old),
    sync,
    (i, { scene }) => {
      read.add(later[i]);
      if ((tagValue(scene)?.length ?? 0) > MAX_SCENE_TAG_CHARS) later[i].wasScene = undefined;
      return true;
    },
    undefined,
    (shape) => {
      const scene = byShape.get(shape)!.wasScene!;
      scene.load("value");
      return { scene };
    },
    budget,
  );
  // What the budget closed on was never asked for: no fingerprint, so a redraw, never a guess.
  for (const e of carriers) if (!read.has(e)) e.wasScene = undefined;
}
