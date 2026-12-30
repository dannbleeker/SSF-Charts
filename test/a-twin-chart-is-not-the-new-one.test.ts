// @vitest-environment jsdom
import { describe, expect, it } from "vitest";
import { insertSceneIntoSlide, updateChartInSlide } from "../src/render/powerpoint";
import { buildChart } from "../src/core/chart";
import { sampleConfig } from "../src/core/samples";
import { faults, installHost, makeSlide } from "./helpers/office-host";
import { $, bootPane } from "./helpers/pane-boot";

describe("a chart with the same settings that was there before", () => {
  it("is not taken for the one a failed update drew", async () => {
    const s = makeSlide("tw1");
    installHost([s], [], s);
    await bootPane();
    const orig = { ...sampleConfig("clustered"), title: "Sales" };
    const more = {
      ...orig,
      data: {
        categories: [...orig.data.categories, "Q9"],
        series: orig.data.series.map((x) => ({ ...x, values: [...x.values, 5] })),
      },
    };
    const b0 = await insertSceneIntoSlide(buildChart(orig), {
      slideId: "tw1",
      tagData: JSON.stringify(orig),
      left: 500,
      top: 40,
    });
    const a = await insertSceneIntoSlide(buildChart(orig), {
      slideId: "tw1",
      tagData: JSON.stringify(orig),
      left: 20,
      top: 40,
    });
    // the same change applied to the other copy first
    await updateChartInSlide(buildChart(more), b0!, { tagData: JSON.stringify(more) });
    const { updateChartOnSlide } = await import("../src/taskpane/update-chart");
    const { createGuard } = await import("../src/taskpane/action-guard");
    const { holdTarget } = (await import("../src/taskpane/edit-target")) as any;
    holdTarget(a!);
    faults.refuseShapeAdds = true;
    await createGuard(document.createElement("button"))(() =>
      updateChartOnSlide(more, a!, { width: orig.width, height: orig.height }),
    )();
    faults.refuseShapeAdds = false;
    expect($("host-note").textContent).toBe("Nothing was changed: the chart on the slide is as it was. Try again.");
  }, 60000);
});
