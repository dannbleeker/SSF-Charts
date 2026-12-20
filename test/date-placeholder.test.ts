// @vitest-environment jsdom
/**
 * A header/footer DATE placeholder on a slide (office-js#6237).
 *
 * On PowerPoint for the web, `slide.shapes.load()` lists the placeholder, and
 * any later read or write addressed to it (a tag, a load) rejects the WHOLE
 * sync with `InvalidParam passed to GetItem(id)`. Header & Footer's "Apply to
 * All" puts one on every slide, so a deck either has none or has them
 * everywhere.
 *
 * The add-in never tags a placeholder: every tag it writes goes onto a shape it
 * drew. So the sweeps that read a tag off every shape on a slide skip them,
 * and the placeholder can no longer take a page of the deck scan, or the
 * same-slide-copy protection, down with it.
 */
import { afterEach, describe, expect, it, vi } from "vitest";
import {
  CHART_PARTS_TAG,
  CHART_TAG,
  insertSceneIntoSlide,
  listChartsInDeck,
  listChartsInSelection,
  loadChartFromSelection,
  readAddedSlides,
  scanIsComplete,
  updateChartInSlide,
} from "../src/render/powerpoint";
import { buildChart } from "../src/core/chart";
import { sampleConfig } from "../src/core/samples";
import { faults, installHost, makeDatePlaceholder, makeShape, makeSlide, userClicksShape } from "./helpers/office-host";

afterEach(() => {
  vi.unstubAllGlobals();
  faults.refuseGroups = 0;
});

type Slide = ReturnType<typeof makeSlide>;
type Shape = Slide["created"][number];

const titled = (title: string) => ({ ...sampleConfig("clustered"), title });
const titlesOf = (scan: Awaited<ReturnType<typeof listChartsInDeck>>) =>
  scan.charts.map((c) => (JSON.parse(c.configJson) as { title: string }).title).sort();

describe("the deck scan on slides that carry a date placeholder", () => {
  async function threeCharts(withPlaceholder: boolean) {
    const slides = [makeSlide("s1"), makeSlide("s2"), makeSlide("s3")];
    installHost(slides, [], slides[0]);
    for (const [i, title] of ["A", "B", "C"].entries())
      await insertSceneIntoSlide(buildChart(titled(title)), {
        tagData: JSON.stringify(titled(title)),
        slideId: slides[i].id,
      });
    // Header & Footer, Apply to All: one on every slide.
    if (withPlaceholder) for (const s of slides) s.created.push(makeDatePlaceholder());
    return slides;
  }

  it("control: the fake's placeholder fails a tag read addressed to it, as the web host does", async () => {
    // Without this the tests below could pass on a placeholder that never
    // refused anything.
    const slide = makeSlide("s1");
    installHost([slide]);
    const ph = makeDatePlaceholder();
    slide.created.push(ph);
    const run = (globalThis as unknown as { PowerPoint: { run: (f: (c: never) => Promise<void>) => Promise<void> } })
      .PowerPoint.run;
    await expect(
      run(async (context: never) => {
        const ctx = context as unknown as {
          presentation: { slides: { getItem(id: string): { shapes: { load(p: string): void; items: Shape[] } } } };
          sync(): Promise<void>;
        };
        const shapes = ctx.presentation.slides.getItem("s1").shapes;
        shapes.load("items/id,items/type");
        await ctx.sync();
        const tag = shapes.items[0].tags.getItemOrNullObject(CHART_TAG);
        (tag as unknown as { load(p: string): void }).load("value");
        await ctx.sync();
      }),
    ).rejects.toThrow(/InvalidParam passed to GetItem/);
  });

  it("finds every chart, and calls the deck complete", async () => {
    await threeCharts(true);
    const scan = await listChartsInDeck();
    expect(titlesOf(scan), "a page with a date placeholder lost its charts").toEqual(["A", "B", "C"]);
    expect(scan.unread, "a page was counted unread because of a placeholder").toBe(0);
    expect(scanIsComplete(scan), "deck-wide Same Scale would refuse this deck every time").toBe(true);
  });

  it("control: the same deck without the placeholder", async () => {
    await threeCharts(false);
    const scan = await listChartsInDeck();
    expect(titlesOf(scan)).toEqual(["A", "B", "C"]);
    expect(scanIsComplete(scan)).toBe(true);
  });
});

/**
 * The same sweep inside an update: `partsNamedByAnotherChart` reads the parts
 * tag off every other shape on the slide, to tell an ungrouped chart from its
 * Ctrl+D copy. A placeholder rejected that read, its catch returned "nobody
 * else names these parts", and an edit of the copy wrote over the original.
 */
describe("a same-slide copy of an ungrouped chart, on a slide with a date placeholder", () => {
  const liveShapes = (slide: Slide) => slide.created.filter((s) => !s.deleted);
  const look = (s: Shape) =>
    JSON.stringify([
      s.deleted,
      +s.left.toFixed(2),
      +s.top.toFixed(2),
      +s.width.toFixed(2),
      s.text ?? null,
      s.fillColor,
    ]);

  /** Ctrl+D as desktop PowerPoint does it: new ids, the SAME tags, offset by `dx`. */
  function duplicate(slide: Slide, shapes: Shape[], dx: number) {
    return shapes.map((s) => {
      const c = makeShape(s.type, s.geo, { left: s.left + dx, top: s.top, width: s.width, height: s.box.height });
      c.name = s.name;
      c.text = s.text;
      c.fillColor = s.fillColor;
      for (const [k, v] of s.tagStore) c.tagStore.set(k, v);
      slide.created.push(c);
      return { from: s, copy: c };
    });
  }

  it("an in-place edit of the COPY leaves the original's shapes as they were", async () => {
    const slide = makeSlide("s1");
    installHost([slide], [], slide);
    faults.refuseGroups = 1000;
    const config = titled("Original");
    await insertSceneIntoSlide(buildChart(config), { tagData: JSON.stringify(config), left: 20, top: 20 });
    faults.refuseGroups = 0;
    const original = liveShapes(slide);
    const anchor = original.find((s) => s.tagStore.has(CHART_TAG))!;
    expect(
      anchor.tagStore.get(CHART_PARTS_TAG),
      "set-up: the fixture needs a loose chart with a parts tag",
    ).toBeTruthy();
    const copyAnchor = duplicate(slide, original, 400).find((x) => x.from === anchor)!.copy;
    slide.created.push(makeDatePlaceholder());
    const before = original.map(look);

    userClicksShape(copyAnchor.id);
    const selected = await loadChartFromSelection();
    expect(selected?.target.shapeId, "set-up: the click did not select the copy").toBe(copyAnchor.id);
    // One value changed: small enough to be written in place.
    const next = {
      ...config,
      data: {
        ...config.data,
        series: config.data.series.map((s, i) =>
          i === 0 ? { ...s, values: s.values.map((v, j) => (j === 0 ? (v ?? 0) + 5 : v)) } : s,
        ),
      },
    };
    await updateChartInSlide(buildChart(next), selected!.target, { tagData: JSON.stringify(next) });
    expect(original.map(look), "editing the copy rewrote the original's bars and labels").toEqual(before);
  });
});

describe("the harness's readback of added slides, on a slide with a date placeholder", () => {
  /**
   * `tagPass` reads `CHART_TAG` off every top-level shape of a page of slides,
   * and a date placeholder rejects the whole sync of any read addressed to it,
   * so the slide came back "undetermined" (`tagRead: false`) where it carries a
   * chart. Harness code only (the self-test, the demo deck), but the rule for
   * every such sweep is the same: skip the placeholders.
   */
  it("reads a slide's chart tag past the placeholder", async () => {
    const slide = makeSlide("s1");
    installHost([slide]);
    await insertSceneIntoSlide(buildChart(titled("A")), { tagData: JSON.stringify(titled("A")), slideId: "s1" });
    slide.created.push(makeDatePlaceholder());
    const { snapshots } = await readAddedSlides(0, 1);
    expect(snapshots[0], "the placeholder hid the slide's chart from the readback").toMatchObject({ tagged: true });
    expect(snapshots[0].tagRead).not.toBe(false);
  });
});

describe("a selection that holds a date placeholder", () => {
  /**
   * The two selection reads (Edit selected chart, and Same Scale on a
   * selection) read the chart tag off every selected shape, and a date
   * placeholder rejects the whole sync of any read addressed to it. Selecting
   * the placeholder took a deliberate click until Ctrl+A, which selects it with
   * everything else: then both reads failed, whatever charts were selected.
   */
  it("reads the selected chart past a selected placeholder", async () => {
    const slide = makeSlide("s1");
    installHost([slide]);
    await insertSceneIntoSlide(buildChart(titled("A")), { tagData: JSON.stringify(titled("A")), slideId: "s1" });
    const placeholder = makeDatePlaceholder();
    slide.created.push(placeholder);
    const chart = slide.created.find((x) => !x.deleted && x.tagStore.has(CHART_TAG))!;
    installHost([slide], [chart, placeholder], slide);
    const { charts: listed } = await listChartsInSelection();
    expect(listed.map((c) => JSON.parse(c.configJson).title)).toEqual(["A"]);
    const one = await loadChartFromSelection();
    expect(one && JSON.parse(one.configJson).title).toBe("A");
  });
});
