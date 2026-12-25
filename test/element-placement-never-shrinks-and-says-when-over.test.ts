// @vitest-environment jsdom
import { describe, expect, it } from "vitest";
import { installHost, makeShape, makeSlide } from "./helpers/office-host";
import { $, bootPane, sleep } from "./helpers/pane-boot";
import { placeChart } from "../src/core/placement";

/**
 * An element cannot be shrunk, but the placement answers a spot that fits only scaled down, of which the pane took the position alone:
 * the full-size element hung off the slide or covered something. And a table (480 x 84) that found no room beside or below landed on a
 * chart by the cascade with "Done." over it. Now an element takes only a spot that fits at full size, then any free spot of its size on
 * the slide (within the margins), and when there is none it says it was placed over what is there. Charts are placed as before.
 */
const SLIDE = { width: 960, height: 540 };

/** A rectangle of the slide's own, as the host lists it. */
const box = (left: number, top: number, width: number, height: number) => ({ left, top, width, height });

type State = { name: string; shapes: ReturnType<typeof box>[]; full?: boolean };
/** Empty; half full (a chart-sized block with no room beside or below, and a free strip above it); full. */
const STATES: State[] = [
  { name: "an empty slide", shapes: [] },
  { name: "a half-full slide", shapes: [box(30, 150, 900, 300)] },
  { name: "a full slide", shapes: [box(0, 0, 960, 540)], full: true },
];
const ELEMENTS = [
  ["harvey-insert", "Harvey ball"],
  ["kpi-insert", "KPI tile"],
  ["table-insert", "table"],
  ["flow-insert", "process flow steps box"],
] as const;

async function press(id: string, existing: ReturnType<typeof box>[]) {
  const slide = makeSlide("s1");
  for (const b of existing) slide.created.push(makeShape("Rectangle", "rectangle", b));
  const ctx: any = installHost([slide], []);
  ctx.presentation.setSelectedSlides(["s1"]);
  await bootPane();
  const before = slide.created.length;
  $(id).click();
  for (let waited = 0; waited < 6000; waited += 250) {
    await sleep(250);
    if (slide.created.slice(before).some((s: any) => !s.deleted)) break;
  }
  await sleep(400);
  const fresh = slide.created.slice(before).filter((s: any) => !s.deleted && s.width > 0) as any[];
  const left = Math.min(...fresh.map((s) => s.left));
  const top = Math.min(...fresh.map((s) => s.top));
  const right = Math.max(...fresh.map((s) => s.left + s.width));
  const bottom = Math.max(...fresh.map((s) => s.top + s.height));
  return {
    drawn: fresh.length,
    rect: box(left, top, right - left, bottom - top),
    note: document.getElementById("host-note")!.textContent ?? "",
  };
}

const crosses = (a: ReturnType<typeof box>, b: ReturnType<typeof box>) =>
  a.left < b.left + b.width && b.left < a.left + a.width && a.top < b.top + b.height && b.top < a.top + a.height;

describe("an element on an empty, a half-full and a full slide", () => {
  for (const state of STATES)
    for (const [id, what] of ELEMENTS)
      it(`${what} on ${state.name}`, async () => {
        const got = await press(id, state.shapes);
        expect(got.drawn, "nothing was drawn").toBeGreaterThan(0);
        const placed = what === "process flow steps box" ? "process flow" : what;
        const over = `No free room on the slide, so the ${placed} was placed over what is there. Drag it where you want it.`;
        if (state.full) {
          expect(got.note).toContain(over);
          return;
        }
        expect(got.note, "said it was over something it was not over").not.toContain("No free room");
        expect(got.rect.left, "off the left edge").toBeGreaterThanOrEqual(0);
        expect(got.rect.top, "off the top edge").toBeGreaterThanOrEqual(0);
        expect(got.rect.left + got.rect.width, "off the right edge").toBeLessThanOrEqual(SLIDE.width);
        expect(got.rect.top + got.rect.height, "off the bottom edge").toBeLessThanOrEqual(SLIDE.height);
        for (const other of state.shapes) expect(crosses(got.rect, other), `${what} covers a shape`).toBe(false);
      }, 40000);
});

describe("placeChart for something that cannot be shrunk", () => {
  const block = [box(0, 0, 960, 470)];
  const size = { width: 300, height: 200 };
  it("a chart is still shrunk into the band that is left", () => {
    const at = placeChart([box(0, 0, 960, 330)], size, { left: 60, top: 90 }, { left: 60, top: 90 }, SLIDE);
    expect(at.shrunk).toBe(true);
    expect(at.moved).toBe("below");
  });
  it("an element takes no shrunk spot: it goes to a free spot of its own size, or the cascade", () => {
    const strip = [box(0, 260, 960, 280)];
    const at = placeChart(strip, size, { left: 60, top: 90 }, { left: 60, top: 90 }, SLIDE, { fullSize: true });
    expect(at).toMatchObject({ shrunk: false, width: 300, height: 200, moved: "elsewhere" });
    expect(crosses(at, strip[0])).toBe(false);
    const none = placeChart(block, size, { left: 60, top: 90 }, { left: 74, top: 104 }, SLIDE, { fullSize: true });
    expect(none).toMatchObject({ shrunk: false, left: 74, top: 104, moved: "cascade" });
  });
  it("is deterministic: the same slide gives the same spot", () => {
    const rects = [box(0, 200, 400, 340), box(560, 200, 400, 340)];
    const a = placeChart(rects, size, { left: 60, top: 90 }, { left: 60, top: 90 }, SLIDE, { fullSize: true });
    const b = placeChart(rects, size, { left: 60, top: 90 }, { left: 60, top: 90 }, SLIDE, { fullSize: true });
    expect(a).toEqual(b);
  });
});
