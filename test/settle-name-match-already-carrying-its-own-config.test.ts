// @vitest-environment jsdom
/**
 * A chart the settle finds BY NAME that already carries exactly the config being written is the chart's own group,
 * tagged: the id/left/top read-back was refused, the tag was not. It is settled, not "not ours", and the pane must not
 * say "no longer editable ... Undo" over it. A DIFFERENT config on the candidate is still somebody else's.
 */
import { afterEach, describe, expect, it, vi } from "vitest";
import { buildChart } from "../src/core/chart";
import { sampleConfig } from "../src/core/samples";
import { mayTakeConfig } from "../src/render/settle";
import { faults, hostSlideSize, installHost, makeSlide } from "./helpers/office-host";
import { bootPane } from "./helpers/pane-boot";

afterEach(() => {
  vi.resetModules();
  faults.groupHidesChildren = false;
  faults.refuseIdLeftTopLoads = 0;
});

describe("mayTakeConfig for a candidate that already carries a config", () => {
  it("accepts it only when the config is the one being written and the box is the draw's", () => {
    expect(mayTakeConfig({ foundById: false, hasConfig: true, ownConfig: true, frameMatches: true })).toBe(true);
    expect(mayTakeConfig({ foundById: false, hasConfig: true, ownConfig: true, frameMatches: false })).toBe(false);
    expect(mayTakeConfig({ foundById: false, hasConfig: true, ownConfig: true })).toBe(false);
  });
  it("still refuses a different config, an unreadable one, and any name match for a caller that holds an id", () => {
    expect(mayTakeConfig({ foundById: false, hasConfig: true, ownConfig: false, frameMatches: true })).toBe(false);
    expect(mayTakeConfig({ foundById: false, hasConfig: true, frameMatches: true })).toBe(false);
    expect(mayTakeConfig({ foundById: false, hasConfig: undefined, frameMatches: true })).toBe(false);
    expect(
      mayTakeConfig({ foundById: false, hasConfig: true, ownConfig: true, frameMatches: true, idHeld: true }),
    ).toBe(false);
  });
});

describe("an Update whose id/left/top read-back is refused twice, over a chart whose new config landed", () => {
  for (const kind of ["pie", "clustered"] as const) {
    it(`${kind}: the result does not claim the settings were lost`, async () => {
      const slides = [makeSlide("s1"), makeSlide("s2")];
      installHost(slides, [], slides[0]);
      faults.groupHidesChildren = true;
      hostSlideSize.cx = 12192000;
      hostSlideSize.cy = 6858000;
      await bootPane();
      const R = await import("../src/render/powerpoint");
      R._resetSlideSizeCache();
      const cfg: any = JSON.parse(JSON.stringify(sampleConfig(kind)));
      cfg.title = "Old";
      cfg._m = "old";
      await R.insertSceneIntoSlide(buildChart(cfg), { tagData: JSON.stringify(cfg), slideId: "s1", left: 30, top: 30 });
      const found = (await R.listChartsInDeck()).charts[0];
      const next: any = JSON.parse(JSON.stringify(cfg));
      next._m = "new";
      next.width = 460;
      faults.refuseIdLeftTopLoads = 2;
      const r: any = await R.updateChartInSlide(buildChart(next), found.target, { tagData: JSON.stringify(next) });
      faults.refuseIdLeftTopLoads = 0;
      const mark = (await R.listChartsInDeck()).charts.map((c) => JSON.parse(c.configJson)._m);
      expect(mark, "precondition: the new config IS on the slide").toEqual(["new"]);
      expect(r.lost, "the pane would print 'no longer editable ... Undo' over this").not.toBe("no-config");
    }, 60000);
  }
});

describe("Same Scale with the id/left/top read-back refused twice, two charts on one slide", () => {
  it("does not say the rescaled charts are no longer editable while the deck scan finds both with the new scale", async () => {
    const slides = [makeSlide("s1"), makeSlide("s2")];
    installHost(slides, [], slides[0]);
    hostSlideSize.cx = 12192000;
    hostSlideSize.cy = 6858000;
    await bootPane();
    const R = await import("../src/render/powerpoint");
    const SS = await import("../src/taskpane/same-scale");
    R._resetSlideSizeCache();
    for (let i = 0; i < 2; i++) {
      const cfg: any = JSON.parse(JSON.stringify(sampleConfig(i ? "line" : "clustered")));
      cfg.title = "C" + i;
      await R.insertSceneIntoSlide(buildChart(cfg), {
        tagData: JSON.stringify(cfg),
        slideId: "s1",
        left: 20 + i * 200,
        top: 30,
      });
    }
    const before = new Map(
      (await R.listChartsInDeck()).charts.map((c) => [JSON.parse(c.configJson).title, c.configJson]),
    );
    faults.refuseIdLeftTopLoads = 2;
    await SS.doSameScale("deck");
    faults.refuseIdLeftTopLoads = 0;
    const note = document.getElementById("host-note")?.textContent ?? "";
    const after = (await R.listChartsInDeck()).charts;
    expect(after.length, "precondition: both charts are re-openable").toBe(2);
    expect(
      after.every((c) => before.get(JSON.parse(c.configJson).title) !== c.configJson),
      "precondition: the new scale IS stored",
    ).toBe(true);
    expect(note).not.toMatch(/no longer editable/);
  }, 60000);
});
