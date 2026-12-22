// @vitest-environment jsdom
/**
 * Same Scale stopped after it replaced a chart whose old shapes it could not list: the note still says they
 * are on the slide, then the Stop sentence. The Stop used to return before `leftOver` was posted.
 */
import { afterEach, beforeEach, describe, expect, it, vi } from "vitest";
import { buildChart } from "../src/core/chart";
import { sampleConfig } from "../src/core/samples";
import { faults, hostSlideSize, installHost, makeSlide } from "./helpers/office-host";
import { $, bootPane, sleep } from "./helpers/pane-boot";

beforeEach(() => {
  vi.resetModules();
});
afterEach(() => {
  faults.refuseIdLeftTopLoads = 0;
  vi.unstubAllGlobals();
  faults.refuseShapeDelete = false;
  faults.refuseGroups = 0;
  faults.groupHidesChildren = false;
});
const PNG = "iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mP8z8BQDwAEhQGAhKmMIQAAAABJRU5ErkJggg==";
vi.mock("../src/taskpane/chart-picture", async (orig) => ({
  ...((await orig()) as object),
  rasterizeScene: async () => PNG,
}));

/** Same Scale, a chart with no parts list is replaced, and the Stop that follows hides what it left. */
async function sameScaleRun(stopAtPush: number | null) {
  const slides = [makeSlide("s1")];
  const ctx = installHost(slides, [], slides[0]) as { presentation: { setSelectedSlides(ids: string[]): void } };
  faults.groupHidesChildren = true;
  hostSlideSize.cx = 12192000;
  hostSlideSize.cy = 6858000;
  await bootPane();
  const R = await import("../src/render/powerpoint");
  R._resetSlideSizeCache();
  const sl = slides[0];
  const kinds = ["clustered", "stacked", "line"] as const;
  for (let i = 0; i < 3; i++) {
    const cfg: any = JSON.parse(JSON.stringify(sampleConfig(kinds[i])));
    cfg.title = `C${i}`;
    faults.refuseGroups = 100000; // ungrouped charts (a grouped one makes the fake count hidden children as unread)
    await R.insertSceneIntoSlide(buildChart(cfg), {
      tagData: JSON.stringify(cfg),
      slideId: "s1",
      left: 20 + i * 130,
      top: 20,
    });
    faults.refuseGroups = 0;
  }
  for (const s of sl.created)
    if (/"C1"/.test(String(s.tagStore.get("POWERCHART_CONFIG") ?? ""))) s.tagStore.delete("POWERCHART_PARTS"); // ... with no parts list
  const { createGuard } = await import("../src/taskpane/action-guard");
  const guard = createGuard(document.createElement("button"));
  ctx.presentation.setSelectedSlides(["s1"]);
  const SS = await import("../src/taskpane/same-scale");
  let pushes = 0;
  const realPush = sl.created.push.bind(sl.created);
  (sl.created as unknown as { push: (...a: unknown[]) => number }).push = (...a) => {
    pushes++;
    if (stopAtPush !== null && pushes === stopAtPush) R.requestStop();
    return realPush(...(a as never[]));
  };
  await guard(() => SS.doSameScale("deck"))();
  await sleep(30);
  R.resetStop();
  return { pushes, text: $("host-note").textContent ?? "", sl };
}

describe("Same Scale + Stop keeps the 'old shapes left on the slide' sentence", () => {
  it("a chart with no parts list is replaced, then Stop", async () => {
    const ran = await sameScaleRun(null);
    expect(ran.text, "precondition: the finished run says the old chart's shapes were left").toMatch(
      /could not be identified and were left/,
    );
    const stop = await sameScaleRun(ran.pushes); // Stop on the last shape drawn: every chart is redrawn
    const loose = stop.sl.created.filter(
      (s) => !s.deleted && s.tagStore.has("POWERCHART_OWNER") && s.type !== "group",
    ).length;
    expect(loose, "precondition: the old chart's shapes are still on the slide").toBeGreaterThan(0);
    expect(stop.text, `Stop note: "${stop.text}"`).toMatch(/could not be identified and were left on the slide/);
    expect(stop.text, "and the Stop is still said").toMatch(/Stopped/);
  }, 120000);
});
