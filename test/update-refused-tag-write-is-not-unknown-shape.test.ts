// @vitest-environment jsdom
/**
 * An Update whose config tag write was REFUSED must not be told "click the chart and press Edit it".
 *
 * Found in round 30: with `refuseTagWrites` armed for good (the host rejects every tag add) and a blind settle listing on top (a
 * short, empty or hollow read of the slide), the Update answered `lost: "unknown-shape"`, and the pane said "PowerPoint would
 * not say where the new chart landed ... click the chart and press Edit it". The config was on no shape at all, so Edit found
 * nothing. `afterSettle` downgraded EVERY failed tag write to `unknown-shape` whenever the look was blind, which is right only
 * where the write went through and its readback was refused (round 29: `refuseIdLeftTopLoads` twice, the add queued and landed).
 *
 * The two are told apart at the write: an add the host rejected is refused (`no-config` stands), an add that was queued and only
 * its readback refused is unconfirmed (a blind look downgrades it to `unknown-shape`).
 */
import { afterEach, describe, expect, it, vi } from "vitest";
import { buildChart } from "../src/core/chart";
import { sampleConfig } from "../src/core/samples";
import { afterSettle } from "../src/render/update-answer";
import { faults, hostSlideSize, installHost, makeSlide } from "./helpers/office-host";
import { bootPane } from "./helpers/pane-boot";

afterEach(() => {
  vi.resetModules();
});

type Cfg = ReturnType<typeof sampleConfig> & { _m?: string };
const F = faults as Record<string, unknown>;

/** Insert one chart, then update it with `arm` armed; answer what the update said and which configs the deck holds afterwards. */
async function updateUnder(arm: () => void) {
  const slides = [makeSlide("s1")];
  installHost(slides, [], slides[0]);
  hostSlideSize.cx = 12192000;
  hostSlideSize.cy = 6858000;
  await bootPane();
  const R = await import("../src/render/powerpoint");
  R._resetSlideSizeCache();
  const cfg = JSON.parse(JSON.stringify(sampleConfig("clustered"))) as Cfg;
  cfg.title = "Chart";
  cfg._m = "old";
  await R.insertSceneIntoSlide(buildChart(cfg), { tagData: JSON.stringify(cfg), slideId: "s1", left: 30, top: 30 });
  const found = (await R.listChartsInDeck()).charts[0];
  const next = JSON.parse(found.configJson) as Cfg;
  next._m = "new";
  next.width = 460;
  arm();
  const back = await R.updateChartInSlide(buildChart(next), found.target, { tagData: JSON.stringify(next) });
  faults.refuseTagWrites = 0;
  faults.refuseIdLeftTopLoads = 0;
  F.readsMissing = 0;
  F.slideReadsEmpty = null;
  F.hollowNameReads = 0;
  const marks = (await R.listChartsInDeck()).charts.map((c) => (JSON.parse(c.configJson) as Cfg)._m);
  return { back, marks };
}

const blinds: [string, () => void][] = [
  ["a short listing (readsMissing)", () => (F.readsMissing = 2)],
  ["an empty slide read (slideReadsEmpty)", () => (F.slideReadsEmpty = "now")],
  ["hollow name reads (hollowNameReads)", () => (F.hollowNameReads = 2)],
];

describe("a refused config tag write is no-config even when the settle's look was blind", () => {
  for (const [what, blind] of blinds) {
    it(`${what}: every tag write refused, so no config is on the slide and the update says no-config`, async () => {
      const r = await updateUnder(() => {
        faults.refuseTagWrites = 100000;
        blind();
      });
      expect(r.marks, "precondition: the new config is on no shape").not.toContain("new");
      expect(r.back?.lost, "Edit finds nothing, so the pane must not say 'click the chart and press Edit it'").toBe(
        "no-config",
      );
    }, 60000);
  }

  it("the write went through and only its readback was refused: a blind look is still unknown-shape", async () => {
    const r = await updateUnder(() => {
      faults.refuseIdLeftTopLoads = 2;
      F.readsMissing = 2;
    });
    expect(r.marks, "precondition: the new config IS on the slide").toContain("new");
    expect(r.back?.lost).toBe("unknown-shape");
  }, 60000);

  it("afterSettle: a blind unsettled chart whose write was refused stays no-config", () => {
    const t = { slideId: "s1", shapeId: "7", left: 0, top: 0, lost: "no-config" as const };
    expect(afterSettle(t, { settled: false, untargeted: false, blind: true, refused: true }).lost).toBe("no-config");
    expect(afterSettle(t, { settled: false, untargeted: false, blind: true, refused: false }).lost).toBe(
      "unknown-shape",
    );
    expect(afterSettle(t, { settled: true, untargeted: false, blind: true, refused: true }).lost).toBeUndefined();
  });
});
