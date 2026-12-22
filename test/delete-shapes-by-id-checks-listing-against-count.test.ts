// @vitest-environment jsdom
/**
 * The wreckage sweep (`deleteShapesById`) does not take a short, empty, hollow or unmatched slide listing for proof.
 *
 * A host that ignores `Shape.delete()` throws nothing, and the sweep counted a delete as gone unless the listing taken
 * behind it still showed the id. A listing that answered short (24 shapes on the slide, 3 listed), empty, hollow or
 * under ids that match nothing we hold showed none of them, so the sweep claimed shapes went that all stayed and the
 * caller worded "remains" from the difference. The listing is now checked against the slide's shape count taken before
 * and behind the delete.
 */
import { afterEach, describe, expect, it, vi } from "vitest";
import { buildChart } from "../src/core/chart";
import { sampleConfig } from "../src/core/samples";
import { faults, hostSlideSize, installHost, makeSlide, type FakeShape } from "./helpers/office-host";

afterEach(() => vi.unstubAllGlobals());
const live = (s: FakeShape) => !s.deleted;

const LISTING_FAULTS: Record<string, () => void> = {
  "a listing short by 3": () => (faults.readsMissing = 3),
  "a listing short by 3, once": () => (faults.readsMissingFirst = 3),
  "an empty listing": () => (faults.hollowReads = 2),
  "a listing under ids that match nothing": () => (faults.unmatchedIdReads = 2),
  "a stale listing of 3 shapes": () => {
    faults.staleListingReads = 2;
    faults.staleListingKeeps = 3;
  },
};

async function drawn() {
  const R = await import("../src/render/powerpoint");
  const U = await import("../src/render/update-chart");
  const slides = [makeSlide("s1")];
  installHost(slides, [], slides[0]);
  faults.groupHidesChildren = true;
  hostSlideSize.cx = 12192000;
  hostSlideSize.cy = 6858000;
  R._resetSlideSizeCache();
  const cfg = JSON.parse(JSON.stringify(sampleConfig("clustered")));
  cfg.title = "D3";
  faults.refuseGroups = 100000;
  await R.insertSceneIntoSlide(buildChart(cfg), { tagData: JSON.stringify(cfg), left: 20, top: 20, slideId: "s1" });
  faults.refuseGroups = 0;
  const ids = slides[0].created.filter(live).map((s) => s.id);
  return { U, slides, ids };
}

describe("a sweep whose delete the host ignored", () => {
  for (const [name, arm] of Object.entries(LISTING_FAULTS))
    it(`does not count shapes gone on ${name}`, async () => {
      const { U, slides, ids } = await drawn();
      arm();
      faults.refuseShapeDelete = true;
      const swept = await U.deleteShapesById("s1", ids);
      faults.refuseShapeDelete = false;
      const stay = slides[0].created.filter(live).length;
      expect(stay, "precondition: the host ignored every delete").toBe(ids.length);
      expect(swept, `the sweep says it took ${swept} of ${ids.length}; none went`).toBe(0);
    });
});

describe("a sweep whose delete the host took", () => {
  it("counts every shape gone on a healthy host", async () => {
    const { U, slides, ids } = await drawn();
    expect(await U.deleteShapesById("s1", ids)).toBe(ids.length);
    expect(slides[0].created.filter(live)).toHaveLength(0);
  });

  for (const [name, arm] of Object.entries(LISTING_FAULTS))
    it(`still counts them gone when the listing is ${name}: the counts say they went`, async () => {
      const { U, slides, ids } = await drawn();
      arm();
      const swept = await U.deleteShapesById("s1", ids);
      expect(slides[0].created.filter(live), "precondition: the delete went").toHaveLength(0);
      expect(swept).toBe(ids.length);
    });

  it("counts them gone when the host refuses id loads by age", async () => {
    const { U, slides, ids } = await drawn();
    faults.strictIdLoads = true;
    const swept = await U.deleteShapesById("s1", ids);
    faults.strictIdLoads = false;
    expect(slides[0].created.filter(live), "precondition: the delete went").toHaveLength(0);
    expect(swept).toBe(ids.length);
  });

  it("counts them gone when the ids will not read", async () => {
    const { U, ids } = await drawn();
    faults.refuseShapeIdLoads = 3;
    expect(await U.deleteShapesById("s1", ids)).toBe(ids.length);
  });
});
