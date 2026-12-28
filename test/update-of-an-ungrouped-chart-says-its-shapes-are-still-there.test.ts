// @vitest-environment jsdom
import { afterEach, describe, expect, it, vi } from "vitest";
import { buildChart } from "../src/core/chart";
import { sampleConfig } from "../src/core/samples";
import { faults, hostSlideSize, installHost, makeSlide, type FakeShape } from "./helpers/office-host";
import { $, bootPane, sleep } from "./helpers/pane-boot";

/**
 * A person who ungroups a chart in PowerPoint removes the group, and the settings with it. Update answered "That chart is no longer
 * on the slide — insert it again" while the chart's shapes stood there, so following the advice drew a second chart beside them.
 * Where the shapes are provably still on the slide the note says so, and to delete them first; nothing left keeps the plain sentence.
 */

vi.mock("../src/taskpane/chart-picture", async (orig) => ({
  ...((await orig()) as object),
  rasterizeScene: async () =>
    "iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mP8z8BQDwAEhQGAhKmMIQAAAABJRU5ErkJggg==",
}));

afterEach(() => {
  vi.resetModules();
  vi.unstubAllGlobals();
  faults.refuseGroups = 0;
  faults.groupHidesChildren = false;
});

const LOOSE = /loose chart shapes are\. If you ungrouped it, .* delete its shapes before you insert it again\.$/;
const GONE =
  "That chart is no longer on the slide. If you undid the last update, select the chart on the slide and press Edit it. Otherwise insert it again.";

async function chart(grouped: boolean) {
  const slides = [makeSlide("s1")];
  installHost(slides, [], slides[0]);
  // A real slide lists a group and not its members.
  faults.groupHidesChildren = true;
  hostSlideSize.cx = 12192000;
  hostSlideSize.cy = 6858000;
  await bootPane();
  const R = await import("../src/render/powerpoint");
  R._resetSlideSizeCache();
  const cfg = JSON.parse(JSON.stringify(sampleConfig("clustered")));
  cfg.title = "A";
  if (!grouped) faults.refuseGroups = 100000;
  await R.insertSceneIntoSlide(buildChart(cfg), { tagData: JSON.stringify(cfg), slideId: "s1", left: 30, top: 30 });
  faults.refuseGroups = 0;
  const found = (await R.listChartsInDeck()).charts[0];
  const created = slides[0].created as FakeShape[];
  const anchor = created.find((s) => s.id === found.target.shapeId)!;
  // What ungrouping does: the group goes, with its tags; its members stay, and the slide lists them.
  const ungroup = () => {
    anchor.deleted = true;
    (anchor as { grouped?: unknown[] }).grouped = [];
  };
  return { R, cfg, created, anchor, ungroup, target: found.target };
}

async function updateNote(cfg: object, target: object): Promise<string> {
  const { updateChartOnSlide } = await import("../src/taskpane/update-chart");
  const { holdTarget } = await import("../src/taskpane/edit-target");
  holdTarget(target as never);
  await updateChartOnSlide({ ...cfg, title: "A2" } as never, target as never, { width: 480, height: 300 });
  await sleep(10);
  return $("host-note").textContent ?? "";
}

describe("an Update of a chart that was ungrouped in PowerPoint", () => {
  for (const grouped of [true, false])
    it(`${grouped ? "a grouped" : "a loose"} chart: says its shapes are still there, and to delete them first`, async () => {
      const c = await chart(grouped);
      c.ungroup();
      const left = c.created.filter((s) => !s.deleted).length;
      expect(left, "precondition: shapes remain").toBeGreaterThan(5);
      const note = await updateNote(c.cfg, c.target);
      expect(note).toMatch(LOOSE);
      expect(note).not.toBe(GONE);
      expect(
        c.created.filter((s) => !s.deleted),
        "nothing was drawn or deleted",
      ).toHaveLength(left);
    });

  for (const [how, dx, dy, scale] of [
    ["dragged far", 700, 400, 1],
    ["dragged off to the left", -100, -10, 1],
    ["enlarged", 0, 0, 3],
  ] as const)
    it(`a chart ${how} before it was ungrouped is said the same`, async () => {
      const c = await chart(true);
      for (const s of c.created) {
        s.left = s.left * scale + dx;
        s.top = s.top * scale + dy;
      }
      c.ungroup();
      expect(await updateNote(c.cfg, c.target)).toMatch(LOOSE);
    });

  it("grouping the pieces again does not bring the settings back: no shape holds them", async () => {
    const c = await chart(true);
    c.ungroup();
    expect(c.created.some((s) => !s.deleted && s.tagStore.has("POWERCHART_CONFIG"))).toBe(false);
    expect((await c.R.listChartsInDeck()).charts).toHaveLength(0);
  });

  it("control: nothing of the chart left keeps the plain sentence", async () => {
    const c = await chart(true);
    for (const s of c.created) s.deleted = true;
    expect(await updateNote(c.cfg, c.target)).toBe(GONE);
  });

  it("control: another chart's shapes elsewhere on the slide do not count", async () => {
    const c = await chart(true);
    for (const s of c.created) s.deleted = true;
    const cfg2 = JSON.parse(JSON.stringify(sampleConfig("clustered")));
    cfg2.title = "B";
    await c.R.insertSceneIntoSlide(buildChart(cfg2), {
      tagData: JSON.stringify(cfg2),
      slideId: "s1",
      left: 500,
      top: 300,
    });
    expect(await updateNote(c.cfg, c.target)).toBe(GONE);
  });

  for (const grouped of [true, false])
    it(`control: two other whole charts standing where it stood (${grouped ? "grouped" : "loose"}) are not its pieces`, async () => {
      const c = await chart(true);
      for (const s of c.created) s.deleted = true;
      if (!grouped) faults.refuseGroups = 100000;
      for (const title of ["B", "C"]) {
        const cfg = { ...JSON.parse(JSON.stringify(sampleConfig("clustered"))), title };
        await c.R.insertSceneIntoSlide(buildChart(cfg), {
          tagData: JSON.stringify(cfg),
          slideId: "s1",
          left: 30,
          top: 30,
        });
      }
      expect(await updateNote(c.cfg, c.target)).toBe(GONE);
    });

  it("a failed extra read falls back to the plain sentence", async () => {
    const c = await chart(true);
    c.ungroup();
    const P = (globalThis as unknown as { PowerPoint: { run: (f: unknown) => Promise<unknown> } }).PowerPoint;
    const real = P.run.bind(P);
    vi.spyOn(P, "run").mockImplementation((f: unknown) => {
      // Only the read the pane makes after the answer "gone" is refused.
      return new Error().stack?.includes("pieces-left") ? Promise.reject(new Error("refused")) : real(f);
    });
    expect(await updateNote(c.cfg, c.target)).toBe(GONE);
  });
});
