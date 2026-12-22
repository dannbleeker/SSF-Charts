// @vitest-environment jsdom
import { afterEach, describe, expect, it, vi } from "vitest";
import { DEMO_SLOT_TAG } from "../src/render/chart-tags";
import { newRunId, runIdMark, runIdsSince, slotTaggedSlideIds } from "../src/render/powerpoint";
import { installHost, makeSlide } from "./helpers/office-host";

/**
 * "Clean up the last round" claims a slide by its slot tag, and a slide pasted in from an EARLIER round mid-round
 * carries the same tag with an older run token. The round's own tokens (`runIdsSince`) say which tags are this round's.
 */
afterEach(() => vi.unstubAllGlobals());

const tagged = (id: string, run: string | null) => {
  const s = makeSlide(id);
  s.tags.add(DEMO_SLOT_TAG, run === null ? "not json" : JSON.stringify({ i: 0, title: "Line", run }));
  return s;
};

describe("slotTaggedSlideIds for one round", () => {
  it("does not claim a slide an earlier round stamped", async () => {
    const earlier = newRunId();
    const mark = runIdMark();
    const mine = newRunId();
    installHost([tagged("earlier", earlier), tagged("mine", mine)]);
    expect(await slotTaggedSlideIds(["earlier", "mine"], runIdsSince(mark))).toEqual(["mine"]);
  });

  it("claims the slides of every run the round minted", async () => {
    const mark = runIdMark();
    const a = newRunId();
    const b = newRunId();
    installHost([tagged("a", a), tagged("b", b)]);
    expect(await slotTaggedSlideIds(["a", "b"], runIdsSince(mark))).toEqual(["a", "b"]);
  });

  it("does not claim a tag whose run cannot be read", async () => {
    const mark = runIdMark();
    newRunId();
    installHost([tagged("garbled", null)]);
    expect(await slotTaggedSlideIds(["garbled"], runIdsSince(mark))).toEqual([]);
  });

  it("without a round to compare against, claims any slide that carries the tag", async () => {
    installHost([tagged("old", "whatever")]);
    expect(await slotTaggedSlideIds(["old"])).toEqual(["old"]);
  });
});
