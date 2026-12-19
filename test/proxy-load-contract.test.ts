// @vitest-environment jsdom
/**
 * Office.js tracks what a load made readable PER PROXY, and so does the fake.
 *
 * Every `getItemOrNullObject(id)`, every item of a collection and every creation
 * handle is its own object that knows only what was loaded on it. The fake used
 * to track it per SHAPE: once any handle had loaded `id`, a handle that had
 * loaded nothing could read `left`. That is how `queuePartReads` asked for
 * `id,name,width,height,type`, `placedOf` read `left` and `top`, and a Ctrl+D
 * original and its copy both failed the ownership proof on a real host — every
 * update then left strays — while every test here stayed green.
 */
import { afterEach, describe, expect, it, vi } from "vitest";
import {
  CHART_PARTS_TAG,
  CHART_TAG,
  insertSceneIntoSlide,
  listChartsInDeck,
  updateChartsInSlides,
} from "../src/render/powerpoint";
import { buildChart } from "../src/core/chart";
import { sampleConfig } from "../src/core/samples";
import { failSyncsOn, faults, installHost, makeShape, makeSlide, trips } from "./helpers/office-host";

afterEach(() => {
  vi.unstubAllGlobals();
  faults.refuseGroups = 0;
});

const NOT_LOADED = /code=PropertyNotLoaded/;

describe("the fake host answers a read only on the proxy whose load was answered", () => {
  function deckWithOneShape() {
    const slide = makeSlide("s1");
    const shape = makeShape("geometric", "rectangle", { left: 11, top: 22, width: 33, height: 44 });
    shape.name = "bar-0";
    slide.created.push(shape);
    installHost([slide]);
    return { slide, shape };
  }

  it("keeps a property unreadable until a load NAMING it has been answered by a sync", async () => {
    const { shape } = deckWithOneShape();
    await PowerPoint.run(async (context) => {
      const held = context.presentation.slides.getItemOrNullObject("s1").shapes.getItemOrNullObject(shape.id);
      held.load("id,name,width,height,type");
      expect(() => held.name, "readable before its sync").toThrow(NOT_LOADED);
      await context.sync();
      expect(held.name).toBe("bar-0");
      expect(held.width).toBe(33);
      // The one `queuePartReads` forgot: loaded properties do not make their neighbours readable.
      expect(() => held.left, "left was never named").toThrow(NOT_LOADED);
      expect(() => held.top, "top was never named").toThrow(NOT_LOADED);
    });
  });

  it("does not let one proxy's load make another proxy onto the same shape readable", async () => {
    const { shape } = deckWithOneShape();
    await PowerPoint.run(async (context) => {
      const shapes = context.presentation.slides.getItemOrNullObject("s1").shapes;
      const a = shapes.getItemOrNullObject(shape.id);
      const b = shapes.getItemOrNullObject(shape.id);
      a.load("id,left,top");
      await context.sync();
      expect(a.left).toBe(11);
      expect(() => b.left, "b never loaded left").toThrow(NOT_LOADED);
      expect(() => b.id, "b never loaded id").toThrow(NOT_LOADED);
    });
  });

  it("answers a collection's items for the projection it was loaded with, and no more", async () => {
    deckWithOneShape();
    await PowerPoint.run(async (context) => {
      const shapes = context.presentation.slides.getItemOrNullObject("s1").shapes;
      shapes.load("items/id,items/name");
      await context.sync();
      const item = shapes.items[0];
      expect(item.name).toBe("bar-0");
      expect(() => item.left, "items/left was not asked for").toThrow(NOT_LOADED);
      // And the same items, read again, are the same proxies as far as loads go.
      expect(() => shapes.items[0].top).toThrow(NOT_LOADED);
      shapes.load("items/left,items/top");
      await context.sync();
      expect(shapes.items[0].left).toBe(11);
    });
  });

  it("does not answer for a load whose sync was refused", async () => {
    const { shape } = deckWithOneShape();
    await PowerPoint.run(async (context) => {
      const held = context.presentation.slides.getItemOrNullObject("s1").shapes.getItemOrNullObject(shape.id);
      held.load("id,left");
      failSyncsOn.add(trips.syncs + 1);
      await context.sync().catch(() => undefined);
      failSyncsOn.clear();
      expect(() => held.left, "a refused sync populated nothing").toThrow(NOT_LOADED);
    });
  });

  it("makes a created shape's properties readable only through a load of its own handle", async () => {
    const slide = makeSlide("s1");
    installHost([slide]);
    await PowerPoint.run(async (context) => {
      const created = context.presentation.slides
        .getItemOrNullObject("s1")
        .shapes.addGeometricShape("rectangle" as never, {
          left: 5,
          top: 6,
          width: 7,
          height: 8,
        });
      expect(() => created.left, "a created shape's geometry is not on its handle").toThrow(NOT_LOADED);
      created.load("id,left");
      await context.sync();
      expect(created.left).toBe(5);
      expect(() => created.top).toThrow(NOT_LOADED);
    });
    // The test's own view is the shape the host holds, which needs no load.
    expect(slide.created[0].top).toBe(6);
  });

  it("reads a group's members through the load of the group's own collection", async () => {
    const slide = makeSlide("s1");
    const member = makeShape("geometric", "rectangle", { left: 1, top: 2, width: 3, height: 4 });
    member.name = "inner";
    const group = makeShape("group", undefined, { left: 0, top: 0, width: 9, height: 9 });
    group.grouped = [member];
    slide.created.push(group);
    installHost([slide]);
    await PowerPoint.run(async (context) => {
      const g = context.presentation.slides.getItemOrNullObject("s1").shapes.getItemOrNullObject(group.id);
      g.load("id");
      await context.sync();
      const members = (g as unknown as { group: { shapes: PowerPoint.ShapeScopedCollection } }).group.shapes;
      members.load("items/id,items/name");
      await context.sync();
      expect(members.items[0].name).toBe("inner");
      expect(() => members.items[0].left).toThrow(NOT_LOADED);
    });
  });
});

describe("a Ctrl+D copy of a loose chart, on a host that reads each proxy only as loaded", () => {
  const config = { ...sampleConfig("clustered"), title: "A" };
  const bigger = (c: typeof config) => ({
    ...c,
    data: {
      categories: [...c.data.categories, "Q5"],
      series: c.data.series.map((s) => ({ ...s, values: [...s.values, 80] })),
    },
  });

  /** An original and a copy offset from it, whose anchor carries the original's parts list verbatim. */
  async function originalAndCopy() {
    const slide = makeSlide("s1");
    installHost([slide], [], slide);
    faults.refuseGroups = 1000;
    await insertSceneIntoSlide(buildChart(config), { tagData: JSON.stringify(config), left: 20, top: 20 });
    const n = slide.created.length;
    await insertSceneIntoSlide(buildChart(config), { tagData: JSON.stringify(config), left: 330, top: 200 });
    faults.refuseGroups = 0;
    const original = slide.created.slice(0, n);
    const anchor = original.find((s) => s.tagStore.get(CHART_TAG))!;
    const copy = slide.created.slice(n);
    copy.find((s) => s.tagStore.get(CHART_TAG))!.tagStore.set(CHART_PARTS_TAG, anchor.tagStore.get(CHART_PARTS_TAG)!);
    return { slide, original, anchor, copy };
  }

  it("updates the original cleanly: its old parts go, and the copy's shapes stay", async () => {
    const { original, anchor, copy } = await originalAndCopy();
    const found = (await listChartsInDeck()).charts.filter((c) => c.target.shapeId === anchor.id);
    expect(found).toHaveLength(1);
    await updateChartsInSlides([
      { scene: buildChart(bigger(config)), target: found[0].target, opts: { tagData: JSON.stringify(bigger(config)) } },
    ]);
    expect(
      original.filter((s) => s !== anchor && s.deleted).length,
      "the original's old parts were not replaced: strays under the redraw",
    ).toBeGreaterThan(0);
    expect(
      original.filter((s) => !s.deleted && s !== anchor),
      "an old part of the original is still on the slide",
    ).toEqual([]);
    expect(copy.filter((s) => s.deleted).length, "the copy's shapes were deleted").toBe(0);
  });
});
