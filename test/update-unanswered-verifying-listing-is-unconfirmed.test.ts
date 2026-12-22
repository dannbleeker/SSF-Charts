// @vitest-environment jsdom
import { afterEach, describe, expect, it, vi } from "vitest";
import { buildChart } from "../src/core/chart";
import { sampleConfig } from "../src/core/samples";
import { faults, hostSlideSize, installHost, makeSlide } from "./helpers/office-host";
import { bootPane } from "./helpers/pane-boot";

/**
 * After a delete, "it is gone" may be concluded only from a listing that ANSWERED and is proven whole. An Update whose verifying
 * listing never answered (the load was refused) read "none of the old chart's shapes are listed" and looked clean, though a host
 * that ignores `delete()` had left the old chart under the new one. Not confirmed is said, as a short listing's is.
 */
const F = faults as Record<string, unknown>;
afterEach(() => {
  vi.resetModules();
  F.refuseShapeDelete = false;
  F.faultShapeCollectionLoad = false;
});

async function update(arm: () => void) {
  const slides = [makeSlide("s1")];
  installHost(slides, [], slides[0]);
  F.groupHidesChildren = true;
  hostSlideSize.cx = 12192000;
  hostSlideSize.cy = 6858000;
  await bootPane();
  const R = await import("../src/render/powerpoint");
  R._resetSlideSizeCache();
  const cfg = JSON.parse(JSON.stringify(sampleConfig("combo")));
  cfg.title = "A";
  await R.insertSceneIntoSlide(buildChart(cfg), { tagData: JSON.stringify(cfg), slideId: "s1", left: 30, top: 30 });
  const found = (await R.listChartsInDeck()).charts[0];
  const next = JSON.parse(found.configJson);
  next.title = "A2";
  next.width = 400;
  arm();
  const back = await R.updateChartInSlide(buildChart(next), found.target, { tagData: JSON.stringify(next) });
  F.faultShapeCollectionLoad = false;
  return { back };
}

describe("a verifying listing that never answered", () => {
  it("an ignored delete behind it is not confirmed, and the answer says the old chart may be there", async () => {
    const r = await update(() => {
      F.refuseShapeDelete = true;
      F.faultShapeCollectionLoad = true;
    });
    expect(r.back, "precondition: the update went on to answer with a target").not.toBeNull();
    expect(r.back?.oldUnconfirmed).toBe(true);
    expect(r.back?.oldNotRemoved, "never both: a listing that answered is the other kind").toBeUndefined();
  }, 60000);

  it("control: a delete the host took, behind a listing that answered, says nothing", async () => {
    const r = await update(() => {});
    expect(r.back?.oldUnconfirmed).toBeUndefined();
    expect(r.back?.oldNotRemoved).toBeUndefined();
    expect(r.back?.leftBehindUnknown).toBeUndefined();
  }, 60000);

  it("control: an ignored delete behind a listing that answered still names what stayed", async () => {
    const r = await update(() => {
      F.refuseShapeDelete = true;
    });
    expect(r.back?.oldNotRemoved).toBeGreaterThan(0);
    expect(r.back?.oldUnconfirmed).toBeUndefined();
  }, 60000);
});
