// @vitest-environment jsdom
import { afterEach, describe, expect, it, vi } from "vitest";
import { buildChart } from "../src/core/chart";
import { buildHarveyBall, buildKpiTile, buildTableScene } from "../src/core/elements";
import { sampleConfig } from "../src/core/samples";
import { isElementName, isEngineName } from "../src/render/part-evidence";
import { allEngineNodeNames, elementScenes } from "./helpers/engine-node-names";
import { faults, hostSlideSize, installHost, makeSlide, type FakeShape } from "./helpers/office-host";
import { $, bootPane, sleep } from "./helpers/pane-boot";

/**
 * After an Update answered "gone", `chartPiecesLeft` counted any two engine-named shapes with no settings and no owner tag as the gone
 * chart's pieces. (a) Two old ungrouped charts (no owner tags): the user deleted A, and B's parts were read as A's, so the note
 * invited deleting B's parts. A shape another chart's parts list names is that chart's. (b) The agenda slides this add-in builds hold
 * untagged shapes named agenda-title, agenda-rule, agenda-item-N, agenda-num-N and agenda-hl-N, which the engine-name test accepts.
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

const LOOSE = /loose chart shapes are\./;
// The pane here holds no chart, so the note says which one it is about.
const GONE = /^About the chart you edited before: That chart is no longer on the slide\. If you undid the last update/;

async function loose(title: string, R: typeof import("../src/render/powerpoint"), left: number) {
  const cfg = { ...JSON.parse(JSON.stringify(sampleConfig("clustered"))), title };
  faults.refuseGroups = 100000;
  await R.insertSceneIntoSlide(buildChart(cfg), { tagData: JSON.stringify(cfg), slideId: "s1", left, top: 30 });
  faults.refuseGroups = 0;
  return cfg;
}

async function setup() {
  const slides = [makeSlide("s1")];
  installHost(slides, [], slides[0]);
  faults.groupHidesChildren = true;
  hostSlideSize.cx = 12192000;
  hostSlideSize.cy = 6858000;
  await bootPane();
  const R = await import("../src/render/powerpoint");
  R._resetSlideSizeCache();
  const created = slides[0].created as FakeShape[];
  return { R, created };
}

async function updateNote(cfg: object, target: object): Promise<string> {
  const { updateChartOnSlide } = await import("../src/taskpane/update-chart");
  await updateChartOnSlide({ ...cfg, title: "A2" } as never, target as never, { width: 480, height: 300 });
  await sleep(10);
  return $("host-note").textContent ?? "";
}

describe("the pieces of a chart that is gone", () => {
  it("another old ungrouped chart's parts are not its pieces", async () => {
    const { R, created } = await setup();
    const cfgA = await loose("A", R, 30);
    const target = (await R.listChartsInDeck()).charts[0]!.target;
    const a = [...created];
    await loose("B", R, 500);
    for (const s of a) s.deleted = true;
    // An older build drew no owner tags.
    for (const s of created) s.tagStore.delete("POWERCHART_OWNER");
    const kept = created.filter((s) => !s.deleted).length;
    expect(kept, "precondition: B's shapes stand").toBeGreaterThan(5);
    expect(await updateNote(cfgA, target)).toMatch(GONE);
    expect(created.filter((s) => !s.deleted)).toHaveLength(kept);
  });

  it("control: a chart whose own anchor is gone still has its pieces said", async () => {
    const { R, created } = await setup();
    const cfgA = await loose("A", R, 30);
    const found = (await R.listChartsInDeck()).charts[0]!.target;
    for (const s of created) s.tagStore.delete("POWERCHART_OWNER");
    created.find((s) => s.id === found.shapeId)!.deleted = true;
    expect(await updateNote(cfgA, found)).toMatch(LOOSE);
  });

  it("an agenda slide's shapes are not its pieces", async () => {
    const { R, created } = await setup();
    const cfgA = await loose("A", R, 30);
    const found = (await R.listChartsInDeck()).charts[0]!.target;
    created.find((s) => s.id === found.shapeId)!.deleted = true;
    let n = 0;
    for (const s of created.filter((x) => !x.deleted)) {
      s.tagStore.clear();
      s.name =
        n === 0 ? "agenda-title" : n === 1 ? "agenda-rule" : ["agenda-item-", "agenda-num-", "agenda-hl-"][n % 3] + n;
      n++;
    }
    expect(await updateNote(cfgA, found)).toMatch(GONE);
  });
});

describe("the shapes of an element", () => {
  it("are told from a chart's by one list, which holds every name an element draws and no chart does", () => {
    for (const { nodes } of elementScenes())
      for (const n of nodes) expect(isElementName(n.name ?? ""), n.name).toBe(true);
    const shared = [...allEngineNodeNames()].filter(([name, where]) => where !== "element" && isElementName(name));
    // A heatmap's cells and a table's shaded ones have one name.
    expect(shared.filter(([name]) => !/^cell-\d+-\d+$/.test(name))).toEqual([]);
  }, 100_000);

  it("are known by the names the host draws them with, a node of several shapes too", async () => {
    const { R, created } = await setup();
    faults.refuseGroups = 100000;
    const table = buildTableScene(
      [
        ["h", "v"],
        ["a", "[hb:50%] 3"],
        ["b", "[up] 4"],
        ["Total", "7"],
      ],
      480,
      { totalRow: true } as never,
    );
    for (const scene of [...elementScenes(), buildHarveyBall(0.5), table])
      await R.insertSceneIntoSlide(scene, { slideId: "s1", left: 30, top: 30 });
    faults.refuseGroups = 0;
    const names = created.map((s) => s.name ?? "");
    expect(names.filter((n) => /-f\d+$/.test(n)).length).toBeGreaterThan(10);
    expect(names.filter((n) => isEngineName(n) && !isElementName(n))).toEqual([]);
  }, 60_000);

  it("ungrouped beside a chart that is gone are not its pieces", async () => {
    const { R } = await setup();
    const tile = buildKpiTile({ label: "Revenue", value: "4.2", delta: "+3" });
    faults.refuseGroups = 100000;
    await R.insertSceneIntoSlide(tile, { slideId: "s1", left: 300, top: 30 });
    faults.refuseGroups = 0;
    const cfg = sampleConfig("clustered");
    const note = await updateNote(cfg, { slideId: "s1", shapeId: "no-such-shape" });
    expect(note).toMatch(GONE);
    expect(note).not.toMatch(LOOSE);
  });
});
