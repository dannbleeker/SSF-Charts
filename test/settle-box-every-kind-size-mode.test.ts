// @vitest-environment jsdom
/**
 * The settle by name must take a chart's OWN group, for every kind, titled or not, at every size down to ~120pt wide and every aspect from 5:1 to 1:3,
 * drawn as shapes or as a picture. Each round changed the box test and each broke a case the last had not looked at:
 * round 24 compared the frame's corner (refused every kind whose ink starts inside the frame), round 25 compared the
 * ink box (refused every picture-mode chart, whose one rectangle is the frame, and a combo under ~213pt wide, whose
 * group starts 10.65pt BEFORE the frame). The only way to keep the next change honest is to sweep the whole product.
 *
 * The other half is what must still be refused: a table beside the chart (settle-name-needs-frame.test.ts) and a decoy
 * group too small to be a chart, which a host that fails to read ids and tags back would otherwise hand the config to.
 */
import { afterEach, describe, expect, it, vi } from "vitest";
import { buildChart } from "../src/core/chart";
import { CHART_KINDS, sampleConfig } from "../src/core/samples";
import { boxMatchesFrame, drawnChartBox, settleUntaggedCharts } from "../src/render/settle";
import type { ChartConfig } from "../src/core/types";
import { installHost, makeSlide } from "./helpers/office-host";

afterEach(() => vi.unstubAllGlobals());

const PNG = "iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mP8z8BQDwAEhQGAhKmMIQAAAABJRU5ErkJggg==";
const FRAME = { left: 20, top: 20 };
const SIZES: [number, number][] = [
  [120, 120],
  [160, 100],
  [200, 150],
  [200, 420],
  [300, 200],
  [480, 300],
  [780, 420],
  // Wide and short, up to 5:1, and tall and narrow, down to 1:3: a pie is height-limited, so its group is a smaller
  // share of the long side than the short one, and a floor taken from each side's own length refused it.
  [800, 250],
  [800, 200],
  [1000, 300],
  [800, 160],
  [900, 180],
  [150, 450],
  [200, 600],
];

function config(kind: (typeof CHART_KINDS)[number]["kind"], titled: boolean, w: number, h: number): ChartConfig {
  const cfg = JSON.parse(JSON.stringify(sampleConfig(kind))) as ChartConfig;
  if (!titled) delete (cfg as { title?: string }).title;
  return { ...cfg, width: w, height: h };
}

describe("a chart's own group or picture is found by name and fitted to its frame, whatever the kind, size and mode, and not written onto", () => {
  for (const { kind } of CHART_KINDS) {
    it(
      kind,
      async () => {
        const R = await import("../src/render/powerpoint");
        const refused: string[] = [];
        for (const titled of [true, false])
          for (const [w, h] of SIZES)
            for (const picture of [false, true]) {
              const slides = [makeSlide("s1")];
              installHost(slides, [], slides[0]);
              const scene = buildChart(config(kind, titled, w, h));
              const extra = picture ? { pictureBase64: PNG } : {};
              await R.insertSceneIntoSlide(scene, { slideId: "s1", ...FRAME, ...extra } as never);
              const blind = new Set<string>();
              const settled = await settleUntaggedCharts(
                [
                  {
                    key: "k",
                    slideId: "s1",
                    tagData: "CFG",
                    box: drawnChartBox(FRAME, scene),
                  },
                ],
                blind,
              );
              const written = slides[0].created.some((s) => !s.deleted && s.tagStore.has("POWERCHART_CONFIG"));
              // Fitted to the frame is what makes it blind (unidentified) and not lost; written onto is never allowed.
              if (settled.has("k") || written || !blind.has("k"))
                refused.push(`${titled ? "titled" : "untitled"} ${w}x${h} ${picture ? "picture" : "native"}`);
            }
        expect(refused, `${kind}: its own chart was written onto or not fitted to its frame`).toEqual([]);
      },
      120000,
    );
  }
});

describe("a group that is not the chart is refused whatever the kind", () => {
  for (const { kind } of CHART_KINDS) {
    it(kind, () => {
      for (const [w, h] of SIZES) {
        const scene = buildChart(config(kind, false, w, h));
        const frame = drawnChartBox(FRAME, scene);
        const cx = FRAME.left + scene.width / 2;
        const cy = FRAME.top + scene.height / 2;
        // A 2x2 or 10x10 group at the very centre of the frame: what a hostile deck plants for a host that cannot read ids.
        for (const s of [2, 10]) {
          const decoy = { left: cx - s / 2, top: cy - s / 2, width: s, height: s };
          expect(boxMatchesFrame(decoy, frame), `${kind} ${w}x${h}: a ${s}x${s} decoy at the centre`).toBe(false);
        }
        // A table beside the chart and one under it.
        const beside = { left: FRAME.left + scene.width + 40, top: FRAME.top, width: 300, height: 120 };
        const under = { left: FRAME.left, top: FRAME.top + scene.height + 30, width: 300, height: 120 };
        expect(boxMatchesFrame(beside, frame), `${kind} ${w}x${h}: beside`).toBe(false);
        expect(boxMatchesFrame(under, frame), `${kind} ${w}x${h}: under`).toBe(false);
      }
    });
  }
});

describe("the kinds that have no ink box still know where their group begins", () => {
  it("every kind has a near corner, and the ones that cannot say their size have no ink box", () => {
    const noInk: string[] = [];
    for (const { kind } of CHART_KINDS) {
      const box = drawnChartBox(FRAME, buildChart(config(kind, false, 480, 300)));
      expect(box.edge, `${kind} has a near corner`).toBeDefined();
      if (!box.ink) noInk.push(kind);
    }
    // Not only the turned kinds: a diagonal line or a polygon makes the extent unknown too.
    expect(noInk).toEqual(expect.arrayContaining(["stacked", "line", "combo", "violin", "pie", "radar"]));
  });

  it("takes a real untitled pie's group (186x268 in a 480x300 frame) and a combo that overhangs its frame", () => {
    const pie = drawnChartBox(FRAME, buildChart(config("pie", false, 480, 300)));
    expect(boxMatchesFrame({ left: 20 + 147, top: 20 + 16, width: 186, height: 268 }, pie)).toBe(true);
    const combo = drawnChartBox(FRAME, buildChart(config("combo", true, 200, 150)));
    expect(boxMatchesFrame({ left: 20 - 10.65, top: 20, width: 200 + 10.65, height: 140 }, combo)).toBe(true);
  });
});
