// @vitest-environment jsdom
/**
 * A real host answers the loads of one batch in the order they were queued: a listing queued BEFORE a delete describes the
 * slide with the shape still on it, one queued behind the delete does not, and a count asked before the delete agrees with the
 * first. The fake answered the count where it stood and the listing once the whole batch had landed, so on every redraw that
 * deletes the two disagreed by the old chart's shapes and a code path that compares them never ran.
 */
import { describe, expect, it } from "vitest";
import { ppRun } from "../src/render/host-run";
import { installHost, makeSlide } from "./helpers/office-host";

describe("the fake host's shape listings, in a batch with a delete", () => {
  it("a listing and a count queued before a delete both describe the slide before it; one behind it does not", async () => {
    const slide = makeSlide("s1");
    installHost([slide], [], slide);
    slide.shapes.addGeometricShape("rectangle", { left: 0, top: 0, width: 10, height: 10 });
    slide.shapes.addGeometricShape("rectangle", { left: 20, top: 0, width: 10, height: 10 });
    await ppRun(async (context) => {
      await context.sync();
      const getSlide = () => context.presentation.slides.getItemOrNullObject("s1");
      const before = getSlide().shapes;
      before.load("items/id");
      const count = getSlide().shapes.getCount();
      slide.created[0].delete();
      const after = getSlide().shapes;
      after.load("items/id");
      await context.sync();
      expect(before.items.length, "the listing queued before the delete").toBe(2);
      expect(count.value, "the count queued before the delete").toBe(2);
      expect(after.items.length, "the listing queued behind the delete").toBe(1);
    });
  });
});
