// @vitest-environment jsdom
/**
 * A settle whose own look at the slide was BLIND must not say the config is unsaved.
 *
 * Found in round 29: updating a grouped chart with `refuseIdLeftTopLoads` armed twice, plus one more host refusal that blinds
 * the settle's re-read (a short, empty or hollow listing, or a group whose box is withheld), answered `lost: "no-config"` and
 * the pane printed "no longer editable ... Undo", while a deck scan afterwards showed the NEW config on the slide. The drawing
 * context reports its tag write failed when the readback of the shape was refused, and the tag has landed anyway; the settle then
 * found no chart in a listing that could not have shown it, and "found nothing" was taken for "config missing".
 *
 * A blind look is `unknown-shape` (the pane says "click the chart and press Edit it"), and a whole look that finds the config
 * truly missing stays `no-config`. Neither ever writes onto a shape found this way (I1).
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

/** Insert `n` charts, then update the first with `arm` armed and `refuseIdLeftTopLoads` twice; answer what the update said and what the deck holds. */
async function updateUnder(arm: () => void, n = 1) {
  const slides = [makeSlide("s1")];
  installHost(slides, [], slides[0]);
  hostSlideSize.cx = 12192000;
  hostSlideSize.cy = 6858000;
  await bootPane();
  const R = await import("../src/render/powerpoint");
  R._resetSlideSizeCache();
  for (let i = 0; i < n; i++) {
    const cfg = JSON.parse(JSON.stringify(sampleConfig("clustered"))) as Cfg;
    cfg.title = `Chart ${i}`;
    cfg._m = "old";
    await R.insertSceneIntoSlide(buildChart(cfg), {
      tagData: JSON.stringify(cfg),
      slideId: "s1",
      left: 30 + i * 250,
      top: 30,
    });
  }
  const found = (await R.listChartsInDeck()).charts[0];
  const next = JSON.parse(found.configJson) as Cfg;
  next._m = "new";
  next.width = 460;
  faults.refuseIdLeftTopLoads = 2;
  arm();
  const back = await R.updateChartInSlide(buildChart(next), found.target, { tagData: JSON.stringify(next) });
  const armed = { ...faults } as Record<string, unknown>;
  // Disarm everything the scenario armed, so the deck scan below is a clean look.
  faults.refuseIdLeftTopLoads = 0;
  (faults as Record<string, unknown>).readsMissing = 0;
  (faults as Record<string, unknown>).slideReadsEmpty = null;
  (faults as Record<string, unknown>).hollowNameReads = 0;
  (faults as Record<string, unknown>).groupSilentOn = [];
  const marks = (await R.listChartsInDeck()).charts.map((c) => (JSON.parse(c.configJson) as Cfg)._m);
  return { back, marks, armed };
}

const blinds: [string, () => void, number][] = [
  ["a short listing (readsMissing)", () => ((faults as Record<string, unknown>).readsMissing = 2), 1],
  ["an empty slide read (slideReadsEmpty)", () => ((faults as Record<string, unknown>).slideReadsEmpty = "now"), 1],
  ["hollow name reads (hollowNameReads)", () => ((faults as Record<string, unknown>).hollowNameReads = 2), 1],
  [
    "a group that will not say how wide it is (groupSilentWidth)",
    () => ((faults as Record<string, unknown>).groupSilentOn = ["width"]),
    2,
  ],
];

describe("a settle that could not see the slide does not call the config unsaved", () => {
  for (const [what, arm, charts] of blinds) {
    it(`${what}: the new config is on the slide and the update does not say no-config`, async () => {
      const r = await updateUnder(arm, charts);
      expect(r.marks, "precondition: the new config IS on the slide, so the chart re-opens").toContain("new");
      expect(r.back?.lost, "the pane prints 'no longer editable ... Undo' over this").not.toBe("no-config");
      expect(r.back?.lost).toBe("unknown-shape");
    }, 60000);
  }

  it("a whole look that finds the config truly missing is still no-config", async () => {
    // The config tag is refused by name every time, the settle's own write included, and the listing is healthy.
    const r = await updateUnder(() => ((faults as Record<string, unknown>).refuseTagNames = ["POWERCHART_CONFIG"]));
    expect(r.marks, "precondition: no config landed anywhere").not.toContain("new");
    expect(r.back?.lost).toBe("no-config");
  }, 60000);

  it("afterSettle: a blind unsettled chart is unknown-shape, a seeing one stays no-config, a settled one is clear", () => {
    const t = { slideId: "s1", shapeId: "7", left: 0, top: 0, lost: "no-config" as const };
    expect(afterSettle(t, { settled: false, untargeted: false, blind: true }).lost).toBe("unknown-shape");
    expect(afterSettle(t, { settled: false, untargeted: false, blind: false }).lost).toBe("no-config");
    expect(afterSettle(t, { settled: false, untargeted: false }).lost).toBe("no-config");
    expect(afterSettle(t, { settled: true, untargeted: false, blind: true }).lost).toBeUndefined();
    expect(
      afterSettle({ ...t, lost: undefined }, { settled: false, untargeted: false, blind: true }).lost,
    ).toBeUndefined();
  });
});
