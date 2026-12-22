// @vitest-environment jsdom
/**
 * An Update of an ungrouped chart with no parts list whose anchor was recovered from the slide's collection (a by-id
 * resolve was refused) says it could not count the old chart's other shapes, instead of nothing.
 *
 * The re-read lists a shape without its tags, so the config tag was never answered, and `unlistedOldShapes` read that as
 * "nothing to say" over 23 old shapes that stayed: "Done." with no leftover said. A config the host ANSWERED as absent
 * is still nothing to say.
 */
import { afterEach, describe, expect, it, vi } from "vitest";
import { buildChart } from "../src/core/chart";
import { sampleConfig } from "../src/core/samples";
import { LEFT_BEHIND_UNKNOWN, unlistedOldShapes } from "../src/render/parts-list-kept";
import { faults, hostSlideSize, installHost, makeSlide, type FakeShape } from "./helpers/office-host";

afterEach(() => vi.unstubAllGlobals());
const live = (s: FakeShape) => !s.deleted;

async function setup() {
  const R = await import("../src/render/powerpoint");
  const slides = [makeSlide("s1")];
  installHost(slides, [], slides[0]);
  faults.groupHidesChildren = true;
  hostSlideSize.cx = 12192000;
  hostSlideSize.cy = 6858000;
  R._resetSlideSizeCache();
  return { R, slides };
}

const clone = (kind: Parameters<typeof sampleConfig>[0]): Record<string, unknown> =>
  JSON.parse(JSON.stringify(sampleConfig(kind)));

describe("an Update whose by-id lookup was refused, of an ungrouped chart with no parts list", () => {
  for (const kind of ["clustered", "line", "pie"] as const)
    it(`says the old shapes could not be counted (${kind})`, async () => {
      const { R, slides } = await setup();
      const cfg = clone(kind);
      cfg.title = "A";
      faults.refuseGroups = 100000;
      faults.refuseTagNames = ["POWERCHART_PARTS"];
      await R.insertSceneIntoSlide(buildChart(cfg as never), {
        tagData: JSON.stringify(cfg),
        left: 20,
        top: 20,
        slideId: "s1",
      });
      faults.refuseGroups = 0;
      faults.refuseTagNames = [];
      const found = (await R.listChartsInDeck()).charts[0];
      expect(found, "precondition: the chart is findable").toBeTruthy();
      const oldIds = new Set(slides[0].created.filter(live).map((s) => s.id));
      const cfg2 = { ...cfg, title: "B", width: ((cfg.width as number | undefined) ?? 480) - 20 };
      faults.refuseGroups = 100000;
      faults.refuseShapeById = true;
      const v = (await R.updateChartInSlide(buildChart(cfg2 as never), found.target, {
        tagData: JSON.stringify(cfg2),
      })) as { leftBehind?: number; leftBehindUnknown?: true; partsUnlisted?: true };
      faults.refuseShapeById = false;
      faults.refuseGroups = 0;
      const oldLeft = slides[0].created.filter((s) => live(s) && oldIds.has(s.id)).length;
      expect(oldLeft, "precondition: old shapes stay beside the redrawn chart").toBeGreaterThan(1);
      expect(
        v.leftBehind ?? v.leftBehindUnknown ?? v.partsUnlisted,
        `${oldLeft} stay: ${JSON.stringify(v)}`,
      ).toBeTruthy();
    });
});

describe("unlistedOldShapes, from proxies alone", () => {
  const target = { slideId: "s", shapeId: "1", left: 0, top: 0 } as never;
  const anchor = { type: "GeometricShape", fill: { type: "Solid" } };
  const config = (isNullObject?: boolean) => ({
    get value(): string {
      throw new Error("PropertyNotLoaded");
    },
    get isNullObject(): boolean {
      if (isNullObject === undefined) throw new Error("PropertyNotLoaded");
      return isNullObject;
    },
  });
  const ask = (cfg: unknown) => unlistedOldShapes({ target, old: anchor as never, config: cfg as never });

  it("an unanswered config tag is unknown; one answered as absent is nothing to say", () => {
    expect(ask(config())).toBe(LEFT_BEHIND_UNKNOWN);
    expect(ask(undefined)).toBe(LEFT_BEHIND_UNKNOWN);
    expect(ask(config(true))).toBeUndefined();
  });
});
