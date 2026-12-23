// @vitest-environment jsdom
/**
 * An ungrouped chart with no saved list of parts loses only its anchor when Same Scale deletes it, and the rest of its
 * shapes stay. When the redraw then fails, "1 chart(s) are now empty" was printed over a slide that still held them: the
 * single-chart path (`sayChartRemoved`) said how many stayed, the deck-wide one (`failedChartsSentences`) did not.
 */
import { afterEach, describe, expect, it, vi } from "vitest";
import { buildChart } from "../src/core/chart";
import { sampleConfig } from "../src/core/samples";
import { buildStoredScene } from "../src/render/scene-limit";
import { estimateOfficeShapes } from "../src/core/scene";
import { faults, failSyncsOn, hostSlideSize, installHost, makeSlide, trips } from "./helpers/office-host";
import { bootPane } from "./helpers/pane-boot";

afterEach(() => {
  vi.resetModules();
  vi.unstubAllGlobals();
  faults.groupHidesChildren = false;
  faults.refuseGroups = 0;
  failSyncsOn.clear();
});

const w = (more: object) => ({ slideId: "s1", strayIds: [], ...more }) as never;

describe("failedChartsSentences for charts that left shapes behind", () => {
  it("says the left-behind shapes of the charts it counts as empty, summed, after the empty sentence", async () => {
    const { failedChartsSentences } = await import("../src/taskpane/failed-draw");
    expect(failedChartsSentences([w({ leftBehind: 20 }), w({ leftBehind: 3 }), w({})])).toEqual([
      "3 chart(s) are now empty; undo (Ctrl+Z) restores them.",
      "The old chart's other 23 shapes could not be identified and were left on the slide.",
    ]);
  });
  it("says 'could not be counted' when a chart's left-behind count is unknown", async () => {
    const { failedChartsSentences } = await import("../src/taskpane/failed-draw");
    const said = failedChartsSentences([w({ leftBehindUnknown: true })]);
    expect(said).toHaveLength(2);
    expect(said[1]).toMatch(/could not be counted/);
  });
  it("does not count shapes twice for a chart whose delete the host ignored or only partly took", async () => {
    const { failedChartsSentences } = await import("../src/taskpane/failed-draw");
    const said = failedChartsSentences([
      w({ oldNoneRemoved: true, oldNotRemoved: 4, leftBehind: 9 }),
      w({ oldNotRemoved: 3, leftBehind: 9 }),
    ]);
    expect(said.join(" ")).not.toMatch(/other \d+ shapes/);
  });
});

describe("Same Scale over an ungrouped chart with no parts list, whose redraw or old-chart removal fails at any sync", () => {
  // CHANGED (draw first, delete after): the chart is no longer deleted before its redraw, so "it is no longer a chart the pane can find"
  // cannot happen: whatever sync fails, the chart is listed (the old one, or the new one, or both). What the old test pinned is kept in
  // the form that still applies: whenever the slide holds MORE than the new chart and the other chart (the old chart's shapes stayed
  // because its removal failed or could not be proven), the note says shapes may still be on the slide.
  it("never loses the chart, and says so when the old chart's shapes stay beside the new one", async () => {
    const bad: string[] = [];
    let hit = 0;
    for (let k = 1; k <= 14; k++) {
      vi.resetModules();
      const slides = [makeSlide("s1"), makeSlide("s2")];
      installHost(slides, [], slides[0]);
      hostSlideSize.cx = 12192000;
      hostSlideSize.cy = 6858000;
      failSyncsOn.clear();
      document.body.innerHTML = "";
      await bootPane();
      const R = await import("../src/render/powerpoint");
      const SS = await import("../src/taskpane/same-scale");
      R._resetSlideSizeCache();
      const sl = slides[0];
      let own = 0;
      let own0 = 0;
      for (let i = 0; i < 2; i++) {
        const cfg: any = JSON.parse(JSON.stringify(sampleConfig(i ? "line" : "clustered")));
        cfg.title = "C" + i;
        if (i === 1) own = estimateOfficeShapes(buildStoredScene(cfg));
        if (i === 0) own0 = estimateOfficeShapes(buildStoredScene(cfg));
        if (i === 0) faults.refuseGroups = 100000;
        await R.insertSceneIntoSlide(buildChart(cfg), {
          tagData: JSON.stringify(cfg),
          slideId: "s1",
          left: 20 + i * 200,
          top: 30,
        });
        faults.refuseGroups = 0;
        if (i === 0) for (const s of sl.created) s.tagStore.delete("POWERCHART_PARTS");
      }
      failSyncsOn.add(trips.syncs + k);
      try {
        await SS.doSameScale("deck");
      } catch {
        /* the pane prints the failure */
      }
      failSyncsOn.clear();
      const note = document.getElementById("host-note")?.textContent ?? "";
      const titles = (await R.listChartsInDeck()).charts.map((c) => JSON.parse(c.configJson).title);
      const live = sl.created.filter((s) => !s.deleted && s.type !== "group").length;
      if (!titles.includes("C0")) bad.push(`k=${k}: the chart was lost (titles ${titles.join(",")})`);
      if (live <= own0 + own + 1) continue;
      hit++;
      if (
        !/may still be on the slide|may remain|still on the slide|could not be removed|could not be (identified|counted)/.test(
          note,
        )
      )
        bad.push(`k=${k}: ${live} shapes on the slide, the two charts own ${own0 + own}: "${note.slice(0, 140)}"`);
    }
    expect(hit, "the sweep must reach a failure that leaves the old chart's shapes beside the new one").toBeGreaterThan(
      0,
    );
    expect(bad).toEqual([]);
  }, 120000);
});
