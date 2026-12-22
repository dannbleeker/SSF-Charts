// @vitest-environment jsdom
/**
 * A slide listing SHORTER than the draw cannot clear a chart of carrying its config: the shape that
 * carries it may be the one the listing left out. Every listed new shape then reads untagged, and the
 * verdict used to be "untagged" (the pane: the chart cannot be reopened) over a chart that is fine.
 * It is "unknown" instead; a listing that holds the whole draw still says "untagged".
 */
import { afterEach, describe, expect, it, vi } from "vitest";
import { buildChart } from "../src/core/chart";
import { sampleConfig } from "../src/core/samples";
import { faults, hostSlideSize, installHost, makeSlide, type FakeShape } from "./helpers/office-host";

// The stand-in listings carry the slide's count as a real one does (`slideShapeIds` queues it in its own sync): these sets are WHOLE.
const wholeSet = async (s: Set<string>) => {
  (await import("../src/render/listing-whole")).noteListingWhole(s, s.size);
  return s;
};

afterEach(() => {
  vi.unstubAllGlobals();
  for (const m of ["host-run", "draw-debris", "host-deadline"]) vi.doUnmock("../src/render/" + m);
});
const live = (s: FakeShape) => !s.deleted;

async function verdictOf(listed: number, drawn: number): Promise<string | undefined> {
  vi.resetModules();
  const tag = { load() {}, isNullObject: true };
  const slide = { shapes: { getItemOrNullObject: () => ({ tags: { getItemOrNullObject: () => tag } }) } };
  vi.doMock("../src/render/host-run", () => ({
    ppRun: async (cb: (c: unknown) => unknown) =>
      cb({ presentation: { slides: { getItemOrNullObject: () => slide } } }),
  }));
  const ids = Array.from({ length: listed }, (_, i) => `n${i}`);
  vi.doMock("../src/render/draw-debris", () => ({ slideShapeIds: async () => wholeSet(new Set(["old", ...ids])) }));
  vi.doMock("../src/render/host-deadline", () => ({ boundedSync: async () => {} }));
  const unnamed = await import("../src/render/unnamed-insert");
  const state = await import("../src/render/run-state");
  await unnamed.explainUnnamedInsert({
    target: undefined,
    slideId: "s1",
    tagged: false,
    opts: { tagData: "{}" } as never,
    before: await wholeSet(new Set(["old"])),
    drawn,
  });
  return state.takeUnnamedUntaggedInsert();
}

describe("the verdict when the listing is shorter than the draw", () => {
  it("fewer new shapes listed than were drawn is unknown", async () => {
    expect(await verdictOf(3, 10)).toBe("unknown");
  });
  it("a listing that holds the whole draw, all untagged, is untagged", async () => {
    expect(await verdictOf(10, 10)).toBe("untagged");
  });
});

describe("an Insert whose slide listing is short and omits the config-carrying shape", () => {
  for (const kind of ["clustered", "line", "pie"] as const)
    for (const missing of [1, 2, 3])
      it(`${kind}, readsMissing=${missing}, refuseIdLeftTopLoads=2: not "untagged"`, async () => {
        vi.resetModules();
        const R = await import("../src/render/powerpoint");
        const slides = [makeSlide("s1")];
        installHost(slides, [], slides[0]);
        faults.groupHidesChildren = true;
        hostSlideSize.cx = 12192000;
        hostSlideSize.cy = 6858000;
        R._resetSlideSizeCache();
        const cfg: any = JSON.parse(JSON.stringify(sampleConfig(kind)));
        cfg.title = "short listing";
        faults.refuseIdLeftTopLoads = 2;
        faults.readsMissing = missing;
        await R.insertSceneIntoSlide(buildChart(cfg), {
          tagData: JSON.stringify(cfg),
          left: 20,
          top: 20,
          slideId: "s1",
        });
        const verdict = R.takeUnnamedUntaggedInsert();
        faults.readsMissing = 0;
        const carriers = slides[0].created.filter((s) => live(s) && s.tagStore.has("POWERCHART_CONFIG")).length;
        expect(carriers, "precondition: the chart IS tagged on the slide").toBeGreaterThan(0);
        expect(verdict, "the pane would say the chart cannot be re-opened").not.toBe("untagged");
      });
});
