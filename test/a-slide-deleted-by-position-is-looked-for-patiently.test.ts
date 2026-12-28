// @vitest-environment jsdom
import { afterEach, expect, it, vi } from "vitest";
import { settleTiming } from "../src/render/draw-first";
import { deleteSlideById } from "../src/render/deck-slides";

/** A slide the host resolves by no id is deleted where it stands; the deck can still list it for a moment, which is not "kept". */
afterEach(() => vi.unstubAllGlobals());

function hostListingADeletedSlide(reads: number) {
  let deleted = false;
  let left = reads;
  const slide = { id: "s2", load: () => {}, delete: () => (deleted = true) };
  const slides = {
    load: () => {},
    get items() {
      return deleted && left-- <= 0 ? [{ id: "s1" }] : [{ id: "s1" }, { id: "s2" }];
    },
    getItemOrNullObject: () => ({ isNullObject: true, load: () => {} }),
    getItemAt: () => slide,
  };
  const context = { presentation: { slides }, sync: async (v?: unknown) => v };
  vi.stubGlobal("PowerPoint", { run: async (f: (c: unknown) => unknown) => f(context) });
}

it("is gone when a later listing says so", async () => {
  settleTiming.pauses = [0, 1, 1, 1];
  hostListingADeletedSlide(2);
  expect(await deleteSlideById("s2")).toBe(true);
});

it("is not gone while every listing holds it", async () => {
  settleTiming.pauses = [0, 1, 1, 1];
  hostListingADeletedSlide(999);
  expect(await deleteSlideById("s2")).toBe(false);
});
