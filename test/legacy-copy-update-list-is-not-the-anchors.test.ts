// @vitest-environment jsdom
import { afterEach, describe, expect, it, vi } from "vitest";
import { buildChart } from "../src/core/chart";
import { sampleConfig } from "../src/core/samples";
import { faults, hostSlideSize, installHost, makeShape, makeSlide, type FakeShape } from "./helpers/office-host";
import { $, bootPane, sleep } from "./helpers/pane-boot";

/**
 * A chart from an old build has no owner tags and its parts list names no anchor. A Ctrl+D copy of it carries the original's
 * list verbatim. Updating the ORIGINAL first and then the COPY used to delete the original's shapes (the copy's list names
 * them, and nothing says they are not the copy's) and leave the copy's own, with nothing said. `list-fit.ts` reads the
 * evidence an update already holds: the listed parts' loaded boxes against the scene the old config rebuilds. A list that
 * sits one shift away from this anchor on every part is another chart's.
 *
 * Every kind and state below is fault-free. The states that are NOT a copy must change nothing: same deletions, same
 * (empty) note, no trace line saying the list is not this chart's.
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

const KINDS = ["clustered", "heatmap", "violin", "pie", "doughnut", "radar", "sunburst"];
const live = (s: FakeShape) => !s.deleted;
type State = "plain" | "moved" | "resized" | "nudged" | "copyfirst" | "copyorig";

async function run(kind: string, state: State) {
  const slides = [makeSlide("s1")];
  installHost(slides, [], slides[0]);
  faults.groupHidesChildren = true;
  hostSlideSize.cx = 12192000;
  hostSlideSize.cy = 6858000;
  await bootPane();
  const R = await import("../src/render/powerpoint");
  R._resetSlideSizeCache();
  const sl = slides[0];
  const cfg = JSON.parse(JSON.stringify(sampleConfig(kind as never)));
  cfg.title = "A";
  faults.refuseGroups = 100000;
  await R.insertSceneIntoSlide(buildChart(cfg), { tagData: JSON.stringify(cfg), slideId: "s1", left: 30, top: 30 });
  faults.refuseGroups = 0;
  const created = sl.created as FakeShape[];
  const mine = created.filter(live);
  for (const s of mine) {
    s.tagStore.delete("POWERCHART_DRAW");
    s.tagStore.delete("POWERCHART_OWNER");
  }
  const anchor = mine.find((s) => s.tagStore.has("POWERCHART_CONFIG"))!;
  if (state === "moved")
    for (const s of mine) {
      s.left += 30;
      s.top += 20;
    }
  if (state === "resized")
    for (const s of mine) {
      s.left = anchor.left + (s.left - anchor.left) * 1.3;
      s.top = anchor.top + (s.top - anchor.top) * 1.2;
      s.width = s.width * 1.3;
      s.box.height = s.box.height * 1.2;
    }
  if (state === "nudged")
    mine
      .filter((s) => s !== anchor)
      .slice(0, 4)
      .forEach((s, i) => {
        s.left += 3 + i;
        s.top += 2;
      });
  const copies: FakeShape[] = [];
  if (state === "copyfirst" || state === "copyorig")
    for (const s of mine) {
      const c = makeShape(s.type, s.geo, { left: s.left + 40, top: s.top + 40, width: s.width, height: s.box.height });
      c.name = s.name;
      c.text = s.text;
      c.fillColor = s.fillColor ?? null;
      for (const [k, v] of s.tagStore) c.tagStore.set(k, v);
      created.push(c);
      copies.push(c);
    }
  const as = (await R.listChartsInDeck()).charts.filter((c) => JSON.parse(c.configJson).title === "A");
  const origC = as.find((c) => mine.some((s) => s.id === c.target.shapeId))!;
  const copyC = as.find((c) => copies.some((s) => s.id === c.target.shapeId));
  const U = await import("../src/taskpane/update-chart");
  const TR = await import("../src/core/trace");
  if (state === "copyfirst") {
    const oc = JSON.parse(origC.configJson);
    oc.title = "A1";
    await U.updateChartOnSlide(oc, origC.target, { width: 480, height: 300 });
  }
  const base = state === "copyfirst" ? copyC! : origC;
  const hostNote = document.getElementById("host-note");
  if (hostNote) hostNote.textContent = "";
  const before = created.filter(live);
  const next = JSON.parse(base.configJson);
  next.title = "A2";
  const mark = TR.traceMark();
  TR.setTracing(true);
  const { holdTarget } = await import("../src/taskpane/edit-target");
  holdTarget(base.target);
  await U.updateChartOnSlide(next, base.target, { width: 480, height: 300 });
  const log = TR.traceLog(mark).entries;
  TR.setTracing(false);
  await sleep(10);
  return {
    asked: log.some((e: { message: string }) => /not this chart's list/.test(e.message)),
    gone: before.filter((s) => !live(s)).length,
    before: before.length,
    note: $("host-note").textContent ?? "",
  };
}

/** How many shapes the update deleted before this change, per kind and state (measured on the parent source). */
const DELETED_BEFORE: Record<string, number> = {
  "clustered/copyorig": 1,
  "clustered/moved": 0,
  "clustered/nudged": 0,
  "clustered/plain": 0,
  "clustered/resized": 0,
  "doughnut/copyorig": 1,
  "doughnut/moved": 54,
  "doughnut/nudged": 54,
  "doughnut/plain": 54,
  "doughnut/resized": 54,
  "heatmap/copyorig": 1,
  "heatmap/moved": 0,
  "heatmap/nudged": 0,
  "heatmap/plain": 0,
  "heatmap/resized": 0,
  "pie/copyorig": 1,
  "pie/moved": 55,
  "pie/nudged": 55,
  "pie/plain": 55,
  "pie/resized": 55,
  "radar/copyorig": 1,
  "radar/moved": 62,
  "radar/nudged": 62,
  "radar/plain": 62,
  "radar/resized": 62,
  "sunburst/copyorig": 1,
  "sunburst/moved": 101,
  "sunburst/nudged": 101,
  "sunburst/plain": 101,
  "sunburst/resized": 101,
  "violin/copyorig": 1,
  "violin/moved": 84,
  "violin/nudged": 84,
  "violin/plain": 84,
  "violin/resized": 84,
};

describe("a legacy chart's list is read against its own anchor", () => {
  for (const kind of KINDS) {
    it(`${kind}: an update of the copy after its original deletes nothing of the original and says shapes may stay`, async () => {
      const r = await run(kind, "copyfirst");
      expect(r.asked, "the parts proved the list is another chart's").toBe(true);
      // only the copy's own anchor goes: the original's redrawn shapes and the copy's old parts are left, and said so
      expect(r.gone, `deleted ${r.gone} of ${r.before}`).toBeLessThanOrEqual(1);
      expect(r.note).toMatch(/some may still be on the slide — check the slide/);
    });
    for (const state of ["plain", "moved", "resized", "nudged", "copyorig"] as const)
      it(`${kind}: a chart's own list (${state}) deletes what it did and says what it said`, async () => {
        const r = await run(kind, state);
        expect(r.asked, "no evidence against the list").toBe(false);
        expect(r.gone).toBe(DELETED_BEFORE[`${kind}/${state}`]);
        if (state === "copyorig")
          expect(r.note).toMatch(/^\d+ other old shapes could not be identified and were left on the slide\.$/);
        else expect(r.note).toBe("");
      });
  }
});
