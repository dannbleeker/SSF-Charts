// @vitest-environment jsdom
/**
 * Insert applies the rule Update applies when its settle could not land: a look that saw nothing is not "no longer editable".
 *
 * `insertSceneIntoSlide` handed the settle no `blind` set, so a refused or empty look after the draw ended as `lost: "no-config"`
 * ("PowerPoint would not save its settings ... insert it again") over a chart whose config the draw's own tag sync may have
 * landed: that sync TIMED OUT, which is not a refusal. Three facts must not share an answer: the host refused the write (no-config),
 * the host never answered and the look saw nothing (unknown-shape), and the config landed (nothing).
 *
 * Reached as: the drawing context's tag sync stalls at some position (the write lands late), the settle's by-id write is refused
 * and its re-read of the slide comes back empty.
 */
import { afterEach, describe, expect, it, vi } from "vitest";
import { buildChart } from "../src/core/chart";
import { sampleConfig } from "../src/core/samples";
import { CHART_TAG } from "../src/render/chart-tags";
import { _setBatchTimeoutForTest } from "../src/render/host-timing";
import { faults, hostSlideSize, installHost, makeSlide, stallSyncOn, trips } from "./helpers/office-host";

afterEach(() => {
  vi.resetModules();
  _setBatchTimeoutForTest(45_000);
  stallSyncOn.clear();
  faults.refuseTagWrites = 0;
  faults.refuseTagNames = [];
  faults.slideReadsEmpty = null;
});

async function insertWithStallAt(k: number | null, afterTheStall: () => void, arm: () => void = () => {}) {
  const slides = [makeSlide("s1")];
  installHost(slides, [], slides[0]);
  hostSlideSize.cx = 12192000;
  hostSlideSize.cy = 6858000;
  const R = await import("../src/render/powerpoint");
  R._resetSlideSizeCache();
  const cfg = JSON.parse(JSON.stringify(sampleConfig("clustered")));
  cfg.title = "Chart";
  stallSyncOn.clear();
  arm();
  if (k !== null) {
    _setBatchTimeoutForTest(15);
    stallSyncOn.add(trips.syncs + k);
    // The deadline fires at 15 ms; what the settle does next meets these faults.
    setTimeout(afterTheStall, 10);
  }
  // A stall in the middle of the draw ends it with an error: that is a different failure, and not this one.
  const back = await R.insertSceneIntoSlide(buildChart(cfg), {
    tagData: JSON.stringify(cfg),
    slideId: "s1",
    left: 30,
    top: 30,
  }).catch(() => "threw" as const);
  await new Promise((r) => setTimeout(r, 120));
  const landed = slides[0].created.some((s) => !s.deleted && s.tagStore.has(CHART_TAG));
  faults.refuseTagNames = [];
  faults.slideReadsEmpty = null;
  _setBatchTimeoutForTest(45_000);
  stallSyncOn.clear();
  return { back, landed };
}

const blindSettle = () => {
  faults.refuseTagNames = [CHART_TAG];
  faults.slideReadsEmpty = "now";
};

describe("an Insert whose tag sync never answered and whose settle could not look", () => {
  it("never says no-config over a chart whose config landed, whichever sync stalls", async () => {
    const seen: string[] = [];
    let unknown = 0;
    for (let k = 1; k <= 14; k++) {
      const r = await insertWithStallAt(k, blindSettle);
      if (r.back === "threw") continue;
      const lost = r.back === null ? "null" : (r.back.lost ?? "none");
      seen.push(`${k}: lost=${lost} landed=${r.landed}`);
      if (lost === "no-config") expect(r.landed, `stall at sync ${k} (${seen.join("; ")})`).toBe(false);
      if (lost === "unknown-shape") unknown++;
    }
    expect(unknown, `a stalled tag sync with a blind settle is unknown-shape: ${seen.join("; ")}`).toBeGreaterThan(0);
  }, 120000);

  it("CONTROL: a config write the host REFUSED, with a blind look, is still no-config", async () => {
    const r = await insertWithStallAt(
      null,
      () => {},
      () => {
        faults.refuseTagWrites = 100000;
        faults.slideReadsEmpty = "now";
      },
    );
    faults.refuseTagWrites = 0;
    expect(r.landed, "precondition: no config on the slide").toBe(false);
    expect(r.back === "threw" ? r.back : r.back?.lost).toBe("no-config");
  }, 60000);

  it("CONTROL: no fault, no lost marker", async () => {
    const r = await insertWithStallAt(null, () => {});
    expect(r.landed).toBe(true);
    expect(r.back === "threw" ? r.back : r.back?.lost).toBeUndefined();
  }, 60000);
});
