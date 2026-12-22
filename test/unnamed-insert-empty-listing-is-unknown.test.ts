// @vitest-environment jsdom
/**
 * An Insert that drew shapes but whose slide listing shows none gained did not LIST them (an empty or
 * short read). That says nothing about their tags, so the verdict is "unknown", not "untagged": "untagged"
 * makes the pane tell the user to Undo over a chart that is fine.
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

async function verdictOfListing(gained: string[]): Promise<string | undefined> {
  vi.resetModules();
  const tag = { load() {}, isNullObject: true };
  const slide = { shapes: { getItemOrNullObject: () => ({ tags: { getItemOrNullObject: () => tag } }) } };
  vi.doMock("../src/render/host-run", () => ({
    ppRun: async (cb: (c: unknown) => unknown) =>
      cb({ presentation: { slides: { getItemOrNullObject: () => slide } } }),
  }));
  vi.doMock("../src/render/draw-debris", () => ({ slideShapeIds: async () => wholeSet(new Set(["old", ...gained])) }));
  vi.doMock("../src/render/host-deadline", () => ({ boundedSync: async () => {} }));
  const unnamed = await import("../src/render/unnamed-insert");
  const state = await import("../src/render/run-state");
  await unnamed.explainUnnamedInsert({
    target: undefined,
    slideId: "s1",
    tagged: false,
    opts: { tagData: "{}" } as never,
    before: await wholeSet(new Set(["old"])),
    drawn: gained.length || 1,
  });
  return state.takeUnnamedUntaggedInsert();
}

describe("the verdict on an unnamed insert", () => {
  it("a listing that shows no new shape is unknown", async () => {
    expect(await verdictOfListing([])).toBe("unknown");
  });
  it("new shapes listed and all read as untagged is still untagged", async () => {
    expect(await verdictOfListing(["n1", "n2"])).toBe("untagged");
  });
});

describe("an Insert with no id whose slide read comes back empty", () => {
  for (const kind of ["clustered", "line", "pie"] as const)
    it(`${kind}: is not called untagged while a new shape carries the config`, async () => {
      vi.resetModules();
      const R = await import("../src/render/powerpoint");
      const slides = [makeSlide("s1")];
      installHost(slides, [], slides[0]);
      faults.groupHidesChildren = true;
      hostSlideSize.cx = 12192000;
      hostSlideSize.cy = 6858000;
      R._resetSlideSizeCache();
      const cfg: any = JSON.parse(JSON.stringify(sampleConfig(kind)));
      cfg.title = "R2";
      faults.refuseIdLeftTopLoads = 2;
      faults.slideReadsEmpty = "now";
      const r = await R.insertSceneIntoSlide(buildChart(cfg), {
        tagData: JSON.stringify(cfg),
        left: 20,
        top: 20,
        slideId: "s1",
      });
      const verdict = R.takeUnnamedUntaggedInsert();
      faults.slideReadsEmpty = null;
      const carriers = slides[0].created.filter((s) => live(s) && s.tagStore.has("POWERCHART_CONFIG")).length;
      expect(r).toBeNull();
      expect(carriers, "precondition: the chart IS tagged on the slide").toBeGreaterThan(0);
      expect(verdict, "the pane would say the chart cannot be re-opened").not.toBe("untagged");
    });
});
