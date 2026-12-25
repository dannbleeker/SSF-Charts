// @vitest-environment jsdom
import { afterAll, describe, expect, it } from "vitest";
import { buildChart } from "../src/core/chart";
import { sampleConfig } from "../src/core/samples";
import { installHost, makeSlide } from "./helpers/office-host";
import { bootPane, sleep } from "./helpers/pane-boot";

afterAll(async () => {
  await sleep(250);
});

describe("updateChartInSlide when a Stop came before the chart's turn", () => {
  it("answers untouched, with the target it was given", async () => {
    installHost([makeSlide("s1")]);
    await bootPane();
    const R = await import("../src/render/powerpoint");
    const cfg: any = JSON.parse(JSON.stringify(sampleConfig("clustered")));
    await R.insertSceneIntoSlide(buildChart(cfg), { tagData: JSON.stringify(cfg), slideId: "s1", left: 20, top: 20 });
    const found = (await R.listChartsInDeck()).charts[0];
    R.requestStop();
    const answer: { untouched?: boolean } = {};
    const next = await R.updateChartInSlide(buildChart(cfg), found.target, { tagData: JSON.stringify(cfg) }, answer);
    R.resetStop();
    expect(next?.shapeId).toBe(found.target.shapeId);
    expect(answer.untouched).toBe(true);
  });
});

describe("Update chart when a Stop came before the chart's turn", () => {
  it("says nothing was changed", async () => {
    const slides = [makeSlide("s1")];
    installHost(slides);
    await bootPane();
    const R = await import("../src/render/powerpoint");
    const cfg: any = JSON.parse(JSON.stringify(sampleConfig("clustered")));
    await R.insertSceneIntoSlide(buildChart(cfg), { tagData: JSON.stringify(cfg), slideId: "s1", left: 20, top: 20 });
    const found = (await R.listChartsInDeck()).charts[0];
    const UP = await import("../src/taskpane/update-chart");
    const { createGuard } = await import("../src/taskpane/action-guard");
    const guard = createGuard(document.createElement("button"));
    const next: any = { ...cfg, title: "B" };
    await guard(async () => {
      R.requestStop();
      await UP.updateChartOnSlide(next, found.target, { width: 480, height: 300 });
    })();
    await sleep(30);
    const text = document.getElementById("host-note")!.textContent ?? "";
    expect(text).toMatch(/Stopped — nothing was changed: the chart on the slide is as it was/);
  });
});
