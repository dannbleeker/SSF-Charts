import { afterEach, beforeEach, describe, expect, it } from "vitest";
import { hostSlideSize, installHost, makeSlide } from "./helpers/office-host";
import { _resetSlideSizeCache, slideSize } from "../src/render/slide-size";

/**
 * MANUAL ("Insert into slide"): "Your deck's real slide size is read from PowerPoint on every
 * insert, not assumed ... including after you change the slide size with the pane still open."
 *
 * `slideSize()` re-asks only rung 1 (pageSetup, PowerPointApi 1.10) once a measurement is cached.
 * A host on 1.8/1.9 answers from rung 2 (exportAsBase64), and that reading is marked authoritative,
 * so after Design > Slide Size the cached size is returned forever: placeChart keeps putting the
 * second chart "beside" the first at 960-wide geometry on a slide that is now 720 wide.
 */
describe("slide size after the user changes it, on a host below PowerPointApi 1.10", () => {
  beforeEach(() => _resetSlideSizeCache());
  afterEach(() => _resetSlideSizeCache());

  it("reads the new size on the next insert", async () => {
    installHost([makeSlide("s1")], [], undefined, (v) => v !== "1.10");
    expect(await slideSize()).toMatchObject({ width: 960, height: 540, source: "exportedSlide" });
    hostSlideSize.cx = 9144000; // the user switches the deck to 4:3 (720pt)
    const next = await slideSize();
    expect(next.width, "still the 16:9 width read before the slide size was changed").toBe(720);
  });
});
