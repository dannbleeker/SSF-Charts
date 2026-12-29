// @vitest-environment jsdom
import { afterEach, describe, expect, it, vi } from "vitest";
import { buildChart } from "../src/core/chart";
import { sampleConfig } from "../src/core/samples";
import { faults, installHost, makeSlide, type FakeShape } from "./helpers/office-host";
import { bootPane } from "./helpers/pane-boot";

/**
 * A chart pasted into another deck lists the ids its shapes had in the old one. Where shapes of an older chart hold those ids now,
 * under the names every chart uses, the next update deleted them. A listed shape with no owner tag is the chart's only where it
 * has the name, size and place the chart's own drawing gives it (`strangersIn` in `list-fit.ts`).
 */
afterEach(() => {
  vi.resetModules();
  vi.unstubAllGlobals();
  faults.refuseGroups = 0;
});
const live = (s: FakeShape) => !s.deleted;
const unmark = (shapes: FakeShape[], names: string[]) =>
  shapes.forEach((s) => names.forEach((n) => s.tagStore.delete(n)));

async function run(kind: string, neighbour: string, nonce: boolean, state: "pasted" | "own", begun = false) {
  const slides = [makeSlide("s1")];
  installHost(slides, [], slides[0]);
  await bootPane();
  const R = await import("../src/render/powerpoint");
  const U = await import("../src/taskpane/update-chart");
  const created = slides[0].created as FakeShape[];
  const draw = async (k: string, title: string, left: number) => {
    const from = created.length;
    const cfg = { ...sampleConfig(k as never), title };
    faults.refuseGroups = 100000;
    await R.insertSceneIntoSlide(buildChart(cfg), { tagData: JSON.stringify(cfg), slideId: "s1", left, top: 30 });
    faults.refuseGroups = 0;
    return created.slice(from).filter(live);
  };
  const old = state === "pasted" ? await draw(neighbour, "Old", 500) : [];
  const mine = await draw(kind, "Mine", 20);
  const parts = (all: FakeShape[]) => all.filter((s) => !s.tagStore.has("POWERCHART_CONFIG"));
  unmark(old, ["POWERCHART_CONFIG", "POWERCHART_PARTS", "POWERCHART_DRAW", "POWERCHART_OWNER"]);
  const anchor = mine.find((s) => s.tagStore.has("POWERCHART_CONFIG"))!;
  // The ids the list names are the old chart's shapes now, as after a paste. An own chart's parts only miss their owner.
  if (state === "pasted")
    anchor.tagStore.set("POWERCHART_PARTS", JSON.stringify(old.slice(0, parts(mine).length).map((s) => s.id)));
  else unmark(parts(mine), ["POWERCHART_OWNER"]);
  if (!nonce) unmark(mine, ["POWERCHART_DRAW", "POWERCHART_OWNER"]);
  // An update that stopped part-way has left its mark behind the fingerprint.
  if (begun) anchor.tagStore.set("POWERCHART_SCENE", `${anchor.tagStore.get("POWERCHART_SCENE")}~`);
  const chart = (await R.listChartsInDeck()).charts.find((c) => c.target.shapeId === anchor.id)!;
  const next = { ...JSON.parse(chart.configJson), title: "New", kind: kind === "clustered" ? "stacked" : "clustered" };
  await U.updateChartOnSlide(next, chart.target, { width: 480, height: 300 });
  const others = created.filter((s) => live(s) && s.type !== "group" && !old.includes(s)).length;
  return { oldLeft: old.filter(live).length, old: old.length, left: others - buildChart(next).nodes.length };
}

describe("shapes that hold the ids of a pasted chart's list", () => {
  for (const nonce of [true, false])
    for (const [kind, neighbour] of [
      ["clustered", "stacked"],
      ["clustered", "clustered"],
      ["heatmap", "heatmap"],
      ["stacked", "waterfall"],
    ])
      it(`${kind} beside an old ${neighbour} chart, ${nonce ? "with" : "without"} a nonce: none is deleted`, async () => {
        const r = await run(kind, neighbour, nonce, "pasted");
        expect(r.oldLeft).toBe(r.old);
      });
  it("nor beside a chart whose last update stopped part-way", async () => {
    const r = await run("clustered", "stacked", false, "pasted", true);
    expect(r.oldLeft).toBe(r.old);
  });
  for (const nonce of [true, false])
    it(`CONTROL: a chart whose parts have no owner, ${nonce ? "with" : "without"} a nonce, leaves nothing behind`, async () => {
      expect((await run("clustered", "", nonce, "own")).left).toBe(0);
    });
});
