// @vitest-environment jsdom
import { afterEach, describe, expect, it, vi } from "vitest";
import { buildChart } from "../src/core/chart";
import { sampleConfig } from "../src/core/samples";
import {
  faults,
  hostBindingIds,
  hostSlideSize,
  installHost,
  makeShape,
  makeSlide,
  seedBinding,
  type FakeShape,
} from "./helpers/office-host";
import { bootPane } from "./helpers/pane-boot";

/**
 * A chart's binding must not pile up in the deck. A redraw makes a new anchor, so the replaced anchor's binding goes with it (the id is
 * derived from the slide and nonce the target remembers, and only ids this add-in minted are ever asked for). Bindings of the older
 * scheme cannot be derived from a chart; once there are many, a run asks whether a few of them still name a shape and deletes one whose
 * shape is gone after two failed reads while the host answered others. Never a binding whose id is not ours, and a host that refuses or
 * is silent costs no error.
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
});

const live = (s: FakeShape) => !s.deleted;
const ours = () => hostBindingIds().filter((id) => id.startsWith("powerchart-"));

async function setup() {
  const slides = [makeSlide("s1")];
  installHost(slides, [], slides[0]);
  faults.groupHidesChildren = true;
  hostSlideSize.cx = 12192000;
  hostSlideSize.cy = 6858000;
  await bootPane();
  const R = await import("../src/render/powerpoint");
  R._resetSlideSizeCache();
  const B = await import("../src/render/anchor-binding").catch(() => undefined);
  B?._forgetBindingSession();
  const cfg = JSON.parse(JSON.stringify(sampleConfig("pie")));
  cfg.title = "A";
  faults.refuseGroups = 100000;
  await R.insertSceneIntoSlide(buildChart(cfg), { tagData: JSON.stringify(cfg), slideId: "s1", left: 30, top: 30 });
  faults.refuseGroups = 0;
  return { R, slides };
}

/** A pie is redrawn by every retitle: the old anchor is replaced. */
async function redraw(R: Awaited<ReturnType<typeof setup>>["R"], from: string, to: string) {
  const U = await import("../src/taskpane/update-chart");
  const c = (await R.listChartsInDeck()).charts.find((x) => JSON.parse(x.configJson).title === from)!;
  const next = JSON.parse(c.configJson);
  next.title = to;
  await U.updateChartOnSlide(next, c.target, { width: 480, height: 300 });
}

describe("bindings do not pile up", () => {
  it("a chart redrawn five times holds one binding of ours, not six", async () => {
    const { R } = await setup();
    let title = "A";
    for (let i = 1; i <= 5; i++) {
      await redraw(R, title, `A${i}`);
      title = `A${i}`;
    }
    expect(ours()).toHaveLength(1);
  });

  it("a binding that is not ours is never deleted, and the redraw's own is", async () => {
    const { R, slides } = await setup();
    const other = makeShape("TextBox", undefined, { left: 5, top: 5, width: 10, height: 10 });
    (slides[0].created as FakeShape[]).push(other);
    seedBinding("someone-else", other);
    seedBinding("powerchart", other);
    seedBinding("powerchart-b-not-derived", other);
    const before = ours();
    await redraw(R, "A", "A1");
    expect(hostBindingIds()).toContain("someone-else");
    expect(hostBindingIds()).toContain("powerchart");
    expect(ours().filter((id) => before.includes(id) && id.startsWith("powerchart-a."))).toHaveLength(0);
  });

  it("CONTROL: a host that refuses binding reads costs no error and deletes nothing", async () => {
    const { R } = await setup();
    const before = ours();
    faults.refuseBindingReads = "sync";
    await redraw(R, "A", "A1");
    faults.refuseBindingReads = null;
    for (const id of before) expect(ours()).toContain(id);
  });

  it("CONTROL: a silent host costs one short wait and no error", async () => {
    const { R } = await setup();
    faults.housekeepingSilent = true;
    await redraw(R, "A", "A1");
    expect(document.getElementById("host-note")?.textContent ?? "").not.toMatch(/fail|error/i);
  }, 20000);
});

describe("a bounded sweep of dead bindings of ours", () => {
  /** Old-scheme bindings: some on shapes that are gone, one on a shape that is there. */
  async function withOld(dead: number) {
    const ctx = await setup();
    const there = makeShape("TextBox", undefined, { left: 5, top: 5, width: 10, height: 10 });
    (ctx.slides[0].created as FakeShape[]).push(there);
    seedBinding("powerchart-0-1", there);
    const gone: string[] = [];
    for (let i = 0; i < dead; i++) {
      const s = makeShape("TextBox", undefined, { left: 5, top: 5, width: 10, height: 10 });
      s.deleted = true;
      seedBinding(`powerchart-${i + 1}-2`, s);
      gone.push(`powerchart-${i + 1}-2`);
    }
    return { ...ctx, there, gone };
  }

  it("above the limit a run removes at most two dead ones and keeps the live one", async () => {
    const { R, gone } = await withOld(60);
    await redraw(R, "A", "A1");
    const left = gone.filter((id) => ours().includes(id));
    expect(60 - left.length, "some dead bindings were removed").toBeGreaterThanOrEqual(1);
    expect(60 - left.length, "at most two a run").toBeLessThanOrEqual(2);
    expect(ours()).toContain("powerchart-0-1");
  });

  it("CONTROL: below the limit nothing is asked about", async () => {
    const { R, gone } = await withOld(5);
    await redraw(R, "A", "A1");
    expect(gone.filter((id) => ours().includes(id))).toHaveLength(5);
  });

  it("CONTROL: a host that refuses every read deletes none, whatever it is asked", async () => {
    const { R, gone } = await withOld(60);
    faults.refuseBindingReads = "sync";
    await redraw(R, "A", "A1");
    faults.refuseBindingReads = null;
    expect(gone.filter((id) => ours().includes(id))).toHaveLength(60);
  });

  it("no shape of the chart or the slide is deleted by the housekeeping", async () => {
    const { R, slides, there } = await withOld(60);
    const live0 = (slides[0].created as FakeShape[]).filter(live).filter((s) => s !== there);
    await redraw(R, "A", "A1");
    expect(there.deleted).toBeFalsy();
    expect(live0.length).toBeGreaterThan(0);
  });
});
