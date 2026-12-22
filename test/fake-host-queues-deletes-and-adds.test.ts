// @vitest-environment jsdom
/**
 * Office.js QUEUES Shape.delete(), Slide.delete() and slides.add(); the host runs them when the sync that
 * carries them commits, and a sync it refuses rolls the whole batch back. The fake applied them at the call,
 * so a refused sync that carried a delete looked like a lost chart.
 */
import { afterEach, describe, expect, it } from "vitest";
import { _ppRunForTest as ppRun } from "../src/render/powerpoint";
import { faults, installHost, makeSlide, trips } from "./helpers/office-host";

const RECT = "rectangle" as unknown as PowerPoint.GeometricShapeType;

afterEach(() => {
  faults.failSyncOn = 0;
});

describe("the fake host applies deletes and adds at the sync that carries them", () => {
  it("a shape delete waits for its sync, lands with it, and is dropped with a refused one", async () => {
    const slide = makeSlide("s1");
    installHost([slide]);
    await ppRun(async (context) => {
      const shapes = context.presentation.slides.getItemOrNullObject("s1").shapes;
      shapes.addGeometricShape(RECT, { left: 0, top: 0, width: 10, height: 10 });
      shapes.addGeometricShape(RECT, { left: 0, top: 0, width: 10, height: 10 });
      await context.sync();
    });
    const [first, second] = slide.created;
    await ppRun(async (context) => {
      const shapes = context.presentation.slides.getItemOrNullObject("s1").shapes;
      shapes.getItemOrNullObject(first.id).delete();
      expect(first.deleted, "applied before its sync").toBe(false);
      await context.sync();
      expect(first.deleted, "not applied by its sync").toBe(true);
      shapes.getItemOrNullObject(second.id).delete();
      faults.failSyncOn = trips.syncs + 1;
      await expect(context.sync()).rejects.toThrow();
      expect(second.deleted, "a refused sync deleted").toBe(false);
    });
  });

  it("a slide add lands with its sync, and a refused sync adds nothing", async () => {
    const deck = [makeSlide("s1")];
    installHost(deck);
    await ppRun(async (context) => {
      context.presentation.slides.add();
      expect(deck.length, "the slide was there before its sync").toBe(1);
      await context.sync();
      expect(deck.length).toBe(2);
      context.presentation.slides.add();
      faults.failSyncOn = trips.syncs + 1;
      await expect(context.sync()).rejects.toThrow();
      expect(deck.length, "a refused sync added a slide").toBe(2);
    });
  });
});
