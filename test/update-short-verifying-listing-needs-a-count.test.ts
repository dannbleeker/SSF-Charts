// @vitest-environment jsdom
import { afterEach, describe, expect, it, vi } from "vitest";
import { buildChart } from "../src/core/chart";
import { sampleConfig } from "../src/core/samples";
import { faults, hostSlideSize, installHost, makeShape, makeSlide } from "./helpers/office-host";
import { bootPane } from "./helpers/pane-boot";

/**
 * After a delete, "it is gone" may be concluded only from a listing that ANSWERED and is PROVEN WHOLE. The listing queued behind
 * an Update's delete was judged short only when the anchor had not been seen by the order read before it, so a host that went
 * blind between the two (an empty or short answer over a slide that held the user's shapes) cleared an ignored delete and the old
 * chart sat under the new one in silence. The slide's shape count, queued in the SAME sync (no sync is added), is what proves a
 * listing whole; a listing the count contradicts, or no count, is "not confirmed", and is said.
 */
const F = faults as Record<string, unknown>;
afterEach(() => {
  vi.resetModules();
});

async function update(arm: () => void, userShapes = true) {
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
  if (userShapes)
    for (const left of [5, 25]) {
      const u = makeShape("geometric", "rectangle", { left, top: 5, width: 9, height: 9 });
      u.name = `User ${left}`;
      slides[0].created.push(u);
    }
  const found = (await R.listChartsInDeck()).charts[0];
  const next = JSON.parse(found.configJson);
  next.title = "A2";
  next.width = 400;
  arm();
  const back = await R.updateChartInSlide(buildChart(next), found.target, { tagData: JSON.stringify(next) });
  return { back, R, slides };
}

describe("a verifying listing that is not proven whole", () => {
  it("an ignored delete behind a listing that went empty is not confirmed, not clean", async () => {
    const r = await update(() => {
      F.refuseShapeDelete = true;
      F.hollowReadsAfter = 1;
    });
    expect(r.back?.oldUnconfirmed).toBe(true);
    expect(r.back?.oldNotRemoved, "never both: no listing answered how many stayed").toBeUndefined();
  }, 60000);

  it("an ignored delete behind a count that never answered still names what its listing shows stayed", async () => {
    const r = await update(() => {
      F.refuseShapeDelete = true;
      F.faultShapeGetCount = true;
    });
    // The listing still NAMES the old shapes the ignored delete kept: those stayed (a minimum); the rest is not confirmed.
    expect(r.back?.oldNotRemoved).toBeGreaterThan(0);
    // The listing still NAMES the old chart's anchor, which the ignored delete kept: a named id is there whether or not the listing is
    // the whole slide, and it names every id the delete was queued for, so nothing is left unconfirmed.
    expect(r.back?.oldNotRemoved).toBeGreaterThan(0);
    expect(r.back?.oldUnconfirmed).toBeUndefined();
  }, 60000);

  it("CONTROL: a delete the host took, with an honest listing and count, says nothing", async () => {
    const r = await update(() => {});
    expect(r.back?.oldUnconfirmed).toBeUndefined();
    expect(r.back?.oldNotRemoved).toBeUndefined();
    expect(r.back?.leftBehindUnknown).toBeUndefined();
  }, 60000);

  it("CONTROL: a slide that held only the chart reads empty behind a working delete and is believed", async () => {
    const r = await update(() => {}, false);
    expect(r.back?.oldUnconfirmed).toBeUndefined();
    expect(r.back?.leftBehindUnknown).toBeUndefined();
  }, 60000);

  it("CONTROL: an ignored delete behind an honest listing and count still names how many stayed", async () => {
    const r = await update(() => {
      F.refuseShapeDelete = true;
    });
    expect(r.back?.oldNotRemoved).toBeGreaterThan(0);
    expect(r.back?.oldUnconfirmed).toBeUndefined();
  }, 60000);
});

describe("the sweep of wreckage (deleteShapesById)", () => {
  async function sweep(arm: () => void) {
    const slides = [makeSlide("s1")];
    installHost(slides, [], slides[0]);
    await bootPane();
    const R = await import("../src/render/powerpoint");
    const a = makeShape("geometric", "rectangle", { left: 1, top: 1, width: 5, height: 5 });
    const b = makeShape("geometric", "rectangle", { left: 9, top: 1, width: 5, height: 5 });
    slides[0].created.push(a, b);
    arm();
    const report = { unconfirmed: 0 };
    const swept = await R.deleteShapesById("s1", [a.id, b.id], report);
    return { swept, report };
  }

  it("does not count a shape gone on a listing that never answered", async () => {
    const r = await sweep(() => {
      F.refuseShapeDelete = true;
      F.faultShapeCollectionLoad = true;
      F.faultShapeGetCount = true;
    });
    expect(r.swept).toBe(0);
    expect(r.report.unconfirmed).toBe(2);
  }, 60000);

  it("CONTROL: a sweep the host honours counts both and confirms both", async () => {
    const r = await sweep(() => {});
    expect(r.swept).toBe(2);
    expect(r.report.unconfirmed).toBe(0);
  }, 60000);

  it("CONTROL: an ignored delete behind an honest listing is known to have stayed, not unconfirmed", async () => {
    const r = await sweep(() => {
      F.refuseShapeDelete = true;
    });
    expect(r.swept).toBe(0);
    expect(r.report.unconfirmed).toBe(0);
  }, 60000);
});

describe("what the pane says of a sweep that is not confirmed", () => {
  it("says the shapes MAY remain, and does not say they could not be removed", async () => {
    const slides = [makeSlide("s1")];
    installHost(slides, [], slides[0]);
    await bootPane();
    const FD = await import("../src/taskpane/failed-draw");
    const a = makeShape("geometric", "rectangle", { left: 1, top: 1, width: 5, height: 5 });
    slides[0].created.push(a);
    F.refuseShapeDelete = true;
    F.faultShapeCollectionLoad = true;
    F.faultShapeGetCount = true;
    const said = await FD.sweepAllWreckage([{ slideId: "s1", strayIds: [a.id] } as never]);
    expect(said).toMatch(/may remain on the slide \(PowerPoint did not confirm it was removed\)/);
    expect(said).not.toMatch(/could not be removed/);
  }, 60000);

  it("CONTROL: an ignored delete behind an honest listing is still said to have stayed", async () => {
    const slides = [makeSlide("s1")];
    installHost(slides, [], slides[0]);
    await bootPane();
    const FD = await import("../src/taskpane/failed-draw");
    const a = makeShape("geometric", "rectangle", { left: 1, top: 1, width: 5, height: 5 });
    slides[0].created.push(a);
    F.refuseShapeDelete = true;
    const said = await FD.sweepAllWreckage([{ slideId: "s1", strayIds: [a.id] } as never]);
    expect(said).toMatch(/could not be removed/);
    expect(said).not.toMatch(/may remain/);
  }, 60000);
});
