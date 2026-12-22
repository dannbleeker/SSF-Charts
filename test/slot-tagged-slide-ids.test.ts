// @vitest-environment jsdom
import { afterEach, describe, expect, it, vi } from "vitest";
import { DEMO_SLOT_TAG } from "../src/render/chart-tags";
import { slotTaggedSlideIds } from "../src/render/powerpoint";
import { installHost, makeSlide } from "./helpers/office-host";

/**
 * "Clean up the last round" deletes the slides the round added, and the id diff between two listings also contains a
 * slide a co-author added while the round ran. `slotTaggedSlideIds` is what says which of them the round made: the
 * ones that carry its slot tag. A slide whose tag cannot be read is not claimed.
 */
afterEach(() => vi.unstubAllGlobals());

describe("slotTaggedSlideIds", () => {
  it("keeps the slides that carry the slot tag and drops one someone else added", async () => {
    const ours = makeSlide("ours");
    ours.tags.add(DEMO_SLOT_TAG, JSON.stringify({ i: 0, title: "Line", run: "r1" }));
    const theirs = makeSlide("co-author");
    const before = makeSlide("before");
    installHost([before, ours, theirs]);
    expect(await slotTaggedSlideIds(["ours", "co-author"])).toEqual(["ours"]);
  });

  it("asks only about the ids it is given, and an empty list asks nothing", async () => {
    const tagged = makeSlide("tagged");
    tagged.tags.add(DEMO_SLOT_TAG, "{}");
    installHost([tagged]);
    expect(await slotTaggedSlideIds([])).toEqual([]);
    expect(await slotTaggedSlideIds(["somewhere-else"])).toEqual([]);
  });
});
