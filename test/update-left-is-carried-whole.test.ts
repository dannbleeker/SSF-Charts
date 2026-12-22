// @vitest-environment jsdom
import { afterEach, describe, expect, it, vi } from "vitest";
import {
  UPDATE_LEFT_KEYS,
  hasUpdateAnswer,
  updateLeftOf,
  withoutUpdateAnswer,
  type UpdateLeft,
} from "../src/render/render-types";
import { faults } from "./helpers/office-host";

/**
 * `UpdateLeft` is what an update left on the slide, and it used to be carried by hand-picked lists in each layer that
 * reports it: Explode's note named five fields of eight and so said "Exploded" in green over a picture whose delete nobody
 * had verified. These tests fail when a field is added to `UpdateLeft` and a layer does not carry it, whichever layer.
 */
const keys = Object.keys(UPDATE_LEFT_KEYS) as (keyof UpdateLeft)[];
/** A value for a field: a count is a number, every other field is a flag. */
const COUNTS = new Set<keyof UpdateLeft>(["looseShapes", "leftBehind", "leftKept", "oldNotRemoved"]);
const sample = (k: keyof UpdateLeft): number | true => (COUNTS.has(k) ? 2 : true);
const only = (k: keyof UpdateLeft): Partial<UpdateLeft> => ({ [k]: sample(k) });

/** Fields that say nothing on their own: a modifier of another field's sentence. */
const SILENT = new Set<keyof UpdateLeft>(["looseUngrouped"]);
/** Fields an Explode must not say, and why: it replaces a picture, one shape, so no OTHER shapes of the old chart can stay. */
const EXPLODE_DROPS = new Set<keyof UpdateLeft>(["leftBehind", "leftBehindUnknown", "looseUngrouped"]);
/** Fields a failed redraw's wreckage can carry (`UpdateWreckage`). */
const WRECKAGE = new Set<keyof UpdateLeft>(["leftBehind", "leftBehindUnknown", "oldNotRemoved", "oldUnconfirmed"]);

afterEach(() => {
  vi.unstubAllGlobals();
  faults.refuseShapeDelete = false;
  faults.slideReadsEmpty = null;
});

describe("the list of fields is the interface", () => {
  it("a counted field is a number in the sample, a flag is true: the sample knows every field", () => {
    expect(keys.length).toBeGreaterThanOrEqual(9);
    for (const k of keys) expect(sample(k)).toBeTruthy();
  });
  it("updateLeftOf hands on every field a target carries, and nothing else", () => {
    const all = Object.fromEntries(keys.map((k) => [k, sample(k)]));
    expect(updateLeftOf({ ...all, slideId: "s1", size: 1 } as never)).toEqual(all);
    expect(updateLeftOf(undefined)).toEqual({});
    for (const k of keys) expect(updateLeftOf(only(k))).toEqual(only(k));
  });
  it("an answer is stripped from a target handed back in, and what it kept for the next update stays", () => {
    for (const k of keys) {
      const kept = UPDATE_LEFT_KEYS[k] === "kept";
      expect(hasUpdateAnswer(only(k)), k).toBe(!kept);
      expect(withoutUpdateAnswer(only(k)), k).toEqual(kept ? only(k) : {});
    }
  });
});

describe("every layer that says what an update left says every field it carries", () => {
  it("shapesLeftSentences says each field, apart from the silent modifiers", async () => {
    const { shapesLeftSentences } = await import("../src/taskpane/failed-draw");
    for (const k of keys) {
      const said = shapesLeftSentences(only(k));
      if (SILENT.has(k)) expect(said, k).toEqual([]);
      else expect(said.join(" "), `a field nothing says: ${k}`).not.toBe("");
    }
  });

  it("a deck-wide run says each field, and adds a count up over the charts", async () => {
    const { shapesLeftIn, shapesLeftSentences } = await import("../src/taskpane/failed-draw");
    for (const k of keys) {
      expect(shapesLeftIn([only(k), {}]), k).toBe(shapesLeftSentences(only(k), true).join(" "));
      if (COUNTS.has(k)) expect(shapesLeftIn([only(k), only(k)]), `${k} summed`).toMatch(/\b4\b/);
    }
  });

  it("Explode says each field it can truthfully say, and drops exactly the ones that are untrue after it", async () => {
    const { explodeSentences } = await import("../src/taskpane/explode");
    for (const k of keys) {
      const said = explodeSentences(only(k));
      if (EXPLODE_DROPS.has(k) || SILENT.has(k)) expect(said, `${k} is not said by Explode`).toEqual([]);
      else expect(said.join(" "), `Explode drops ${k}`).not.toBe("");
    }
  });

  it("the note of a failed redraw says each field its wreckage can carry", async () => {
    const { chartGoneSentences } = await import("../src/taskpane/failed-draw");
    const bare = chartGoneSentences({ slideId: "s1", at: { left: 0, top: 0 }, strayIds: [] }, false).join(" ");
    for (const k of keys) {
      if (!WRECKAGE.has(k)) continue;
      // oldNotRemoved says it with the lead sentence, and leftBehind and leftBehindUnknown after it.
      const w = { slideId: "s1", at: { left: 0, top: 0 }, strayIds: [], ...only(k) };
      expect(chartGoneSentences(w as never, false).join(" "), `a wreckage field nothing says: ${k}`).not.toBe(bare);
    }
  });

  it("the picture rung of the Update ladder hands on every field of the wreckage whole", () => {
    const w = {
      slideId: "s1",
      at: { left: 0, top: 0 },
      strayIds: [],
      ...Object.fromEntries([...WRECKAGE].map((k) => [k, sample(k)])),
    };
    expect(Object.keys(updateLeftOf(w as never)).sort()).toEqual([...WRECKAGE].sort());
  });
});
