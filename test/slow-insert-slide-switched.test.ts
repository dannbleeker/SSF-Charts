// @vitest-environment jsdom
import { afterEach, describe, expect, it, vi } from "vitest";
import { installHost, makeShape, makeSlide, userClicksShape } from "./helpers/office-host";
import { $, bootPane, sleep } from "./helpers/pane-boot";

/**
 * THE USER MOVES TO ANOTHER SLIDE WHILE THE SLOW-INSERT QUESTION IS OPEN.
 *
 * Insert works out the free corner on the slide that was showing when the button was pressed, then asks (a crowded
 * slide makes the add slow). The box stays open as long as the user likes. Answered "Add here anyway" from an empty
 * slide 2, the chart was drawn on slide 2, squeezed into slide 1's free corner, with the note "Placed beside the last
 * chart and scaled to fit" about a chart that is not on that slide.
 *
 * The rule: the chart goes where the user IS when they answer, and its place, size and note are worked out for that
 * slide. The same for "as a picture" and for a slide of its own. If the slide they land on is crowded too, nothing is
 * asked again.
 */

/** A slide holding 80 small shapes: crowded enough for the question, with free room only at the bottom right. */
function crowded(id: string) {
  const s = makeSlide(id);
  for (let i = 0; i < 80; i++) {
    s.created.push(
      makeShape("geometricShape", "rectangle", {
        left: 40 + (i % 4) * 120,
        top: 70 + Math.floor(i / 4) * 12,
        width: 110,
        height: 10,
      }) as never,
    );
  }
  return s;
}
const liveShapes = (s: ReturnType<typeof makeSlide>) => s.created.filter((x: any) => !x.deleted) as any[];
const live = (s: ReturnType<typeof makeSlide>) => liveShapes(s).length;
const boxOf = (s: ReturnType<typeof makeSlide>) => {
  const b = liveShapes(s).map((x) => x.box);
  return {
    left: Math.min(...b.map((x) => x.left)),
    top: Math.min(...b.map((x) => x.top)),
    right: Math.max(...b.map((x) => x.left + x.width)),
    bottom: Math.max(...b.map((x) => x.top + x.height)),
  };
};
const offerOpen = async () => {
  for (let i = 0; i < 300 && $("slow-offer").hidden; i++) await sleep(20);
  return !$("slow-offer").hidden;
};
const idle = async () => {
  for (let i = 0; i < 1000 && ($("insert") as HTMLButtonElement).disabled; i++) await sleep(10);
  await sleep(100);
};
const note = () => $("host-note").textContent ?? "";

/** The pane opened on slide 1 of the given deck, with Insert pressed and the question showing. */
async function questionOpen(deck: ReturnType<typeof makeSlide>[]) {
  const ctx: any = installHost(deck as never);
  await bootPane();
  ctx.presentation.setSelectedSlides([deck[0].id]);
  $("insert").click();
  expect(await offerOpen(), "the slow-insert question did not open").toBe(true);
  return ctx;
}
const goTo = async (ctx: any, id: string) => {
  ctx.presentation.setSelectedSlides([id]);
  userClicksShape(null);
  await sleep(300);
};
const answer = async (id: string) => {
  $(id).click();
  await sleep(100);
  await idle();
};

/** A rasteriser that works in jsdom: every decode succeeds at once and yields the same bytes. */
function workingRaster() {
  class QuickImage {
    onload: (() => void) | null = null;
    onerror: (() => void) | null = null;
    set src(_v: string) {
      Promise.resolve().then(() => this.onload?.());
    }
  }
  vi.stubGlobal("Image", QuickImage);
  vi.spyOn(HTMLCanvasElement.prototype, "getContext").mockReturnValue({
    scale() {},
    drawImage() {},
  } as unknown as CanvasRenderingContext2D);
  vi.spyOn(HTMLCanvasElement.prototype, "toDataURL").mockReturnValue("data:image/png;base64,RASTER");
  vi.spyOn(URL, "createObjectURL").mockImplementation(() => "blob:x");
  vi.spyOn(URL, "revokeObjectURL").mockImplementation(() => {});
}

afterEach(() => {
  vi.restoreAllMocks();
  vi.unstubAllGlobals();
});

describe("answering the slow-insert question after moving to another slide", () => {
  it("'Add here anyway' draws the chart on the slide now showing, in its own place and at its own size", async () => {
    const deck = [crowded("s1"), makeSlide("s2")];
    const ctx = await questionOpen(deck);
    await goTo(ctx, "s2");
    await answer("slow-offer-here");
    expect(live(deck[0]), "slide 1 was touched").toBe(80);
    expect(live(deck[1]), "nothing was drawn on the slide the user was looking at").toBeGreaterThan(20);
    const b = boxOf(deck[1]);
    // The empty slide's own origin and the chart's own size (480x300), not slide 1's free corner.
    expect(b.left).toBe(60);
    expect(b.top).toBe(90);
    expect(b.right - b.left).toBeGreaterThanOrEqual(470);
    expect(b.bottom - b.top).toBeGreaterThanOrEqual(290);
    expect(note(), "a note about neighbours that are not on this slide").not.toMatch(/beside|scaled/i);
  }, 60000);

  it("'As a picture' puts the picture on the slide now showing", async () => {
    workingRaster();
    const deck = [crowded("s1"), makeSlide("s2")];
    const ctx = await questionOpen(deck);
    await goTo(ctx, "s2");
    await answer("slow-offer-picture");
    expect(live(deck[0])).toBe(80);
    const pictures = liveShapes(deck[1]).filter((x) => x.imageBase64 === "RASTER");
    expect(pictures.length, `the picture did not land on slide 2 (note: ${note()})`).toBe(1);
    expect(pictures[0].box.left).toBe(60);
    expect(pictures[0].box.top).toBe(90);
    expect(pictures[0].box.width).toBeGreaterThanOrEqual(470);
  }, 60000);

  it("'On a slide of its own' adds the slide at the end of the deck and leaves both slides alone", async () => {
    const deck = [crowded("s1"), makeSlide("s2")];
    const ctx = await questionOpen(deck);
    await goTo(ctx, "s2");
    await answer("slow-offer-own");
    expect(deck.length).toBe(3);
    expect(live(deck[0])).toBe(80);
    expect(live(deck[1])).toBe(0);
    expect(live(deck[2])).toBeGreaterThan(20);
    expect(boxOf(deck[2]).left).toBe(60);
    expect(note()).toBe("Done.");
  }, 60000);

  it("does not ask again when the slide it moved to is crowded too, and places the chart around ITS shapes", async () => {
    const deck = [crowded("s1"), crowded("s2")];
    const ctx = await questionOpen(deck);
    await goTo(ctx, "s2");
    $("slow-offer-here").click();
    await sleep(100);
    expect($("slow-offer").hidden, "the question came back for the second slide").toBe(true);
    await idle();
    expect($("slow-offer").hidden).toBe(true);
    expect(live(deck[0])).toBe(80);
    expect(live(deck[1])).toBeGreaterThan(100);
  }, 60000);

  it("works out the slide it landed on when the slide it pressed on was deleted meanwhile", async () => {
    const deck = [crowded("s1"), makeSlide("s2")];
    const ctx = await questionOpen(deck);
    deck.splice(0, 1);
    await goTo(ctx, "s2");
    await answer("slow-offer-here");
    expect(deck.length).toBe(1);
    expect(live(deck[0]), "the chart did not land on the slide that is left").toBeGreaterThan(20);
    expect(boxOf(deck[0]).left).toBe(60);
    expect(note()).not.toMatch(/Failed/);
  }, 60000);

  it("never hits a chart on the slide it moved to: that chart is neither replaced nor drawn over", async () => {
    // Slide 2 already holds a chart of ours, and it is the thing selected when the question is answered.
    const deck = [makeSlide("s1"), makeSlide("s2")];
    const ctx: any = installHost(deck as never);
    await bootPane();
    ctx.presentation.setSelectedSlides(["s2"]);
    $("insert").click();
    for (let i = 0; i < 200 && note() !== "Done."; i++) await sleep(50);
    expect(note()).toBe("Done.");
    const before = liveShapes(deck[1]);
    const chartBox = boxOf(deck[1]);
    // Crowd slide 1 and press Insert there.
    for (const s of crowded("x").created) deck[0].created.push(s);
    ctx.presentation.setSelectedSlides(["s1"]);
    userClicksShape(null);
    await sleep(300);
    $("insert").click();
    expect(await offerOpen()).toBe(true);
    await goTo(ctx, "s2");
    userClicksShape(before[0].id);
    await sleep(300);
    await answer("slow-offer-here");
    const after = liveShapes(deck[1]);
    for (const s of before) expect(s.deleted, "a shape of the chart on slide 2 was deleted").toBeFalsy();
    expect(after.length, "no second chart on slide 2").toBeGreaterThan(before.length);
    expect(live(deck[0])).toBe(80);
    const fresh = after.filter((s) => !before.includes(s));
    const overlap = fresh.some(
      (s) =>
        s.box.left < chartBox.right - 1 &&
        s.box.left + s.box.width > chartBox.left + 1 &&
        s.box.top < chartBox.bottom - 1 &&
        s.box.top + s.box.height > chartBox.top + 1,
    );
    expect(overlap, "the new chart was drawn over the one already on slide 2").toBe(false);
  }, 90000);

  it("'On a slide of its own' with no move: full size at the origin, and no note about neighbours that are not there", async () => {
    // Slide 1 is crowded enough that the chart was planned into its free corner, scaled and \"beside\" something.
    const deck = [crowded("s1")];
    await questionOpen(deck);
    await answer("slow-offer-own");
    expect(deck.length).toBe(2);
    expect(live(deck[0])).toBe(80);
    const b = boxOf(deck[1]);
    expect(b.left).toBe(60);
    expect(b.top).toBe(90);
    expect(b.right - b.left, "scaled down on a slide with room").toBeGreaterThanOrEqual(470);
    expect(b.bottom - b.top).toBeGreaterThanOrEqual(290);
    expect(note()).not.toMatch(/beside what is on the slide|scaled to fit/i);
    expect(note()).toBe("Done.");
  }, 60000);

  it("control: the user stays on the slide they pressed on, and the chart goes into that slide's free corner", async () => {
    const deck = [crowded("s1"), makeSlide("s2")];
    await questionOpen(deck);
    await answer("slow-offer-here");
    expect(live(deck[1])).toBe(0);
    expect(live(deck[0])).toBeGreaterThan(100);
    expect(note()).toMatch(/Placed beside what is on the slide|Scaled to fit/);
  }, 60000);
});
