// @vitest-environment jsdom
import { afterEach, describe, expect, it, vi } from "vitest";
import { buildChart, DEFAULT_SIZE } from "../src/core/chart";
import type { ChartConfig } from "../src/core/types";
import { setTracing, traceLog } from "../src/core/trace";
import { insertSceneIntoSlide, listChartsInDeck, updateChartsInSlides } from "../src/render/powerpoint";
import { faults, installHost, makeSlide, trips, type FakeShape } from "./helpers/office-host";
import { $, bootPane, sleep } from "./helpers/pane-boot";

/**
 * AN UPDATE THAT COULD NOT ASK THE HOST WHETHER THE CHART IS STILL THERE IS NOT AN UPDATE OF A DELETED CHART.
 *
 * `ownAnchors` confirms the shape under a remembered id in a sync of its own when the resolve sync did not answer
 * for it. When that sync failed (a transient refusal) every such chart was dropped as "not there", the update
 * answered `[]`, and the pane said "That chart is no longer on the slide — insert it again." and let go of the
 * target: over a chart nothing had touched, so inserting it again made a duplicate.
 */
// A raster that costs nothing: the iterations a failing sync does not reach the confirmation in fall down the ladder to it.
const PNG = "iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mP8z8BQDwAEhQGAhKmMIQAAAABJRU5ErkJggg==";
vi.mock("../src/taskpane/chart-picture", async (orig) => ({
  ...((await orig()) as object),
  rasterizeScene: async () => PNG,
}));
afterEach(() => {
  vi.unstubAllGlobals();
  setTracing(false);
  faults.refuseGroups = 0;
  faults.refuseShapeById = false;
  faults.tagsUndefinedOn = 0;
  faults.failSyncOn = 0;
});
const first = {
  kind: "stacked",
  ...DEFAULT_SIZE,
  data: { categories: ["A", "B"], series: [{ name: "S1", values: [3, 4] }] },
} as ChartConfig;
const second = { ...first, title: "Edited" } as ChartConfig;
const wasDeleted = (s: FakeShape): boolean => (s as unknown as { deleted?: boolean }).deleted === true;
const modes = [
  // Refused by id is no longer one: the slide is read again then, with the settings, and there is nothing left to confirm.
  ["tags would not queue", () => (faults.tagsUndefinedOn = 1)],
] as const;
const confirmFailed = () => traceLog().entries.some((e) => e.message.includes("could not be confirmed"));

async function armed(arm: () => void, n: number) {
  const slide = makeSlide("s1");
  installHost([slide], [], slide);
  faults.refuseGroups = 100000;
  await insertSceneIntoSlide(buildChart(first), { tagData: JSON.stringify(first), left: 20, top: 20 });
  const found = (await listChartsInDeck()).charts[0];
  const anchor = slide.created.find((s) => s.id === found.target.shapeId)!;
  arm();
  setTracing(false);
  setTracing(true);
  faults.failSyncOn = trips.syncs + n;
  return { found, anchor };
}

describe("a failed confirmation sync", () => {
  for (const [name, arm] of modes) {
    it(`is answered as unconfirmed, not as a deleted chart (${name})`, async () => {
      let reached = 0;
      for (let n = 6; n <= 11; n++) {
        const { found, anchor } = await armed(arm, n);
        let next: Awaited<ReturnType<typeof updateChartsInSlides>> | undefined;
        try {
          next = await updateChartsInSlides(
            [{ scene: buildChart(second), target: found.target, opts: { tagData: JSON.stringify(second) } }],
            () => undefined,
          );
        } catch {
          continue;
        }
        if (!confirmFailed()) continue;
        reached++;
        expect(wasDeleted(anchor), "the chart was deleted").toBe(false);
        expect(next.length).toBe(0);
        expect(next.unconfirmed, `sync ${n}: a live chart was answered as gone`).toEqual([0]);
      }
      expect(reached, "the confirmation sync was never the one that failed").toBeGreaterThan(0);
    }, 120000);

    it(`says so in the pane and keeps the chart's target (${name})`, async () => {
      let reached = 0;
      for (let n = 6; n <= 11; n++) {
        const slide = makeSlide("s1");
        installHost([slide], [], slide);
        faults.refuseGroups = 100000;
        vi.resetModules();
        await bootPane();
        const R = await import("../src/render/powerpoint");
        const T = await import("../src/core/trace");
        await R.insertSceneIntoSlide(buildChart(first), { tagData: JSON.stringify(first), left: 20, top: 20 });
        const found = (await R.listChartsInDeck()).charts[0];
        const [{ state }, UP, { createGuard }] = await Promise.all([
          import("../src/taskpane/pane-state"),
          import("../src/taskpane/update-chart"),
          import("../src/taskpane/action-guard"),
        ]);
        state.editTarget = found.target;
        arm();
        T.setTracing(false);
        T.setTracing(true);
        faults.failSyncOn = trips.syncs + n;
        const guard = createGuard(document.createElement("button"));
        await guard(() => UP.updateChartOnSlide(second, found.target, { width: 480, height: 300 }))().catch(() => {});
        await sleep(20);
        const failed = T.traceLog().entries.some((e) => e.message.includes("could not be confirmed"));
        T.setTracing(false);
        faults.failSyncOn = 0;
        if (!failed) continue;
        reached++;
        const text = $("host-note").textContent ?? "";
        expect(text, `sync ${n}`).not.toMatch(/no longer on the slide|insert it again/i);
        expect(text, `sync ${n}`).toMatch(/would not confirm/i);
        expect(state.editTarget, "the pane let go of a chart that is still there").toBe(found.target);
      }
      expect(reached, "the confirmation sync was never the one that failed").toBeGreaterThan(0);
    }, 240000);
  }
});
