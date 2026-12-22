// @vitest-environment jsdom
/**
 * The settle's look at the slide and the settle's write are different failures and must not share an answer.
 *
 * A look the host refused (the shape-collection load threw) saw nothing: the new chart carries its config, and the update must
 * say "click the chart and press Edit it" (`unknown-shape`), never "no longer editable" (`no-config`). A write the host refused
 * left no config anywhere, and `no-config` is then the truth.
 */
import { afterEach, describe, expect, it, vi } from "vitest";
import { buildChart } from "../src/core/chart";
import { sampleConfig } from "../src/core/samples";
import { CHART_TAG } from "../src/render/chart-tags";
import { faults, hostSlideSize, installHost, makeSlide } from "./helpers/office-host";
import { bootPane } from "./helpers/pane-boot";

afterEach(() => {
  vi.resetModules();
});

type Cfg = ReturnType<typeof sampleConfig> & { _m?: string };

async function updateUnder(arm: () => void) {
  const slides = [makeSlide("s1")];
  installHost(slides, [], slides[0]);
  hostSlideSize.cx = 12192000;
  hostSlideSize.cy = 6858000;
  await bootPane();
  const R = await import("../src/render/powerpoint");
  R._resetSlideSizeCache();
  const cfg = JSON.parse(JSON.stringify(sampleConfig("clustered"))) as Cfg;
  cfg._m = "old";
  await R.insertSceneIntoSlide(buildChart(cfg), { tagData: JSON.stringify(cfg), slideId: "s1", left: 30, top: 30 });
  const found = (await R.listChartsInDeck()).charts[0];
  const next = JSON.parse(found.configJson) as Cfg;
  next._m = "new";
  next.width = 460;
  // The drawing context's config write is refused (its read-back is what fails), so the settle has its turn.
  faults.refuseIdLeftTopLoads = 2;
  arm();
  const back = await R.updateChartInSlide(buildChart(next), found.target, { tagData: JSON.stringify(next) });
  faults.refuseIdLeftTopLoads = 0;
  faults.faultShapeCollectionLoad = false;
  faults.refuseTagNames = [];
  const marks = (await R.listChartsInDeck()).charts.map((c) => (JSON.parse(c.configJson) as Cfg)._m);
  return { back, marks };
}

describe("a settle whose look the host refused", () => {
  it("is blind (click the chart and press Edit it), not 'no longer editable', when the new config is on the slide", async () => {
    const r = await updateUnder(() => {
      faults.faultShapeCollectionLoad = true;
    });
    expect(r.marks).toContain("new");
    expect(r.back?.lost).toBe("unknown-shape");
  }, 60000);

  it("CONTROL: a settle whose WRITE the host refused keeps 'no-config', because no config is on the slide", async () => {
    const r = await updateUnder(() => {
      faults.refuseTagNames = [CHART_TAG];
    });
    expect(r.marks).not.toContain("new");
    expect(r.back?.lost).toBe("no-config");
  }, 60000);
});
