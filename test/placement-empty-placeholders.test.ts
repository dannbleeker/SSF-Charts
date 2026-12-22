import { beforeEach, describe, expect, it } from "vitest";
import { installHost, makePlaceholder, makeShape, makeSlide } from "./helpers/office-host";
import { _resetSlideSizeCache } from "../src/render/slide-size";
import { placeOnCurrentSlide } from "../src/taskpane/slide-placement";

/**
 * MANUAL ("Insert into slide"): the chart is placed clear of whatever is already on the slide.
 * The stock "Title and Content" layout has an EMPTY content placeholder under the title. Counted as
 * occupied it left no room beside or below anything, so every chart cascaded to 60,90 and
 * overlapped the title by 43pt. An empty body or content placeholder is space and a chart fills
 * it; an empty title is not, and non-empty placeholders stay obstacles.
 */
const TITLE = { left: 66, top: 29, width: 828, height: 104 };
const BODY = { left: 66, top: 144, width: 828, height: 343 };
const CHART = { width: 480, height: 300 };

const overlapsTitle = (at: { left: number; top: number; width: number }) =>
  at.top < TITLE.top + TITLE.height && at.left < TITLE.left + TITLE.width && at.left + at.width > TITLE.left;

async function onSlide(shapes: ReturnType<typeof makeShape>[]) {
  const slide = makeSlide("s1");
  slide.created.push(...shapes);
  installHost([slide]);
  return slide;
}

describe("a chart inserted on a fresh Title and Content slide", () => {
  beforeEach(() => _resetSlideSizeCache());

  it("fills the empty content placeholder and stays off the title", async () => {
    await onSlide([makePlaceholder("Title", TITLE), makePlaceholder("Content", BODY)]);
    const { at } = await placeOnCurrentSlide(CHART);
    expect(at).toMatchObject(BODY);
    expect(overlapsTitle(at)).toBe(false);
  });

  it("does not pour a second chart into a placeholder a chart already covers", async () => {
    const slide = await onSlide([makePlaceholder("Title", TITLE), makePlaceholder("Content", BODY)]);
    // The first chart sits over the placeholder, which makes the placeholder taken. (A full-width
    // title leaves no room beside or below it, so the second chart takes the cascade, as on any
    // slide with room in neither direction.)
    slide.created.push(makeShape("Group", undefined, { left: 66, top: 144, width: 400, height: 300 }));
    const { at } = await placeOnCurrentSlide(CHART);
    expect(at).not.toMatchObject(BODY);
  });

  it("an empty title alone is still an obstacle", async () => {
    await onSlide([makePlaceholder("Title", TITLE)]);
    const { at } = await placeOnCurrentSlide(CHART);
    expect(overlapsTitle(at)).toBe(false);
  });

  it("a content placeholder with text in it is still occupied", async () => {
    await onSlide([makePlaceholder("Title", TITLE), makePlaceholder("Content", BODY, "Agenda")]);
    const { at } = await placeOnCurrentSlide(CHART);
    expect(at).not.toMatchObject(BODY);
  });

  it("a content placeholder that holds something is still occupied", async () => {
    const table = makePlaceholder("Content", BODY);
    table.placeholderFormat.containedType = "Table";
    await onSlide([makePlaceholder("Title", TITLE), table]);
    const { at } = await placeOnCurrentSlide(CHART);
    expect(at).not.toMatchObject(BODY);
  });

  it("keeps today's placement when the host will not describe its placeholders", async () => {
    const body = makePlaceholder("Content", BODY);
    body.placeholderFormat.load = () => {
      throw new Error("placeholderFormat is not available");
    };
    await onSlide([makePlaceholder("Title", TITLE), body]);
    const { at, occupied } = await placeOnCurrentSlide(CHART);
    expect(occupied).toHaveLength(2);
    expect(at).not.toMatchObject(BODY);
  });

  it("does not ask the date placeholder anything", async () => {
    const date = makePlaceholder("Date", { left: 36, top: 500, width: 216, height: 29 }, "", "Date Placeholder 3");
    date.placeholderFormat.load = () => {
      throw new Error("a date placeholder must not be re-addressed");
    };
    await onSlide([makePlaceholder("Title", TITLE), makePlaceholder("Content", BODY), date]);
    const { at } = await placeOnCurrentSlide(CHART);
    expect(at).toMatchObject(BODY);
  });
});

describe("elements are placed like charts", () => {
  beforeEach(() => _resetSlideSizeCache());

  it("a second element lands clear of the first, and no element is poured into a placeholder", async () => {
    const slide = await onSlide([makePlaceholder("Title", TITLE), makePlaceholder("Content", BODY)]);
    const origin = { left: 120, top: 160 };
    const first = (await placeOnCurrentSlide({ width: 24, height: 24 }, { origin, fill: false })).at;
    expect([first.width, first.height]).toEqual([24, 24]);
    slide.created.push(makeShape("GeometricShape", "Ellipse", first));
    const second = (await placeOnCurrentSlide({ width: 24, height: 24 }, { origin, fill: false })).at;
    expect(second.left === first.left && second.top === first.top).toBe(false);
  });
});
