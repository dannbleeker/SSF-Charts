// @vitest-environment jsdom
import { afterEach, describe, expect, it, vi } from "vitest";
import {
  CHART_PARTS_TAG,
  CHART_TAG,
  insertSceneIntoSlide,
  listChartsInDeck,
  updateChartInSlide,
} from "../src/render/powerpoint";
import { buildChart } from "../src/core/chart";
import { sampleConfig } from "../src/core/samples";
import type { ChartConfig } from "../src/core/types";
import { faults, installHost, makeSlide } from "./helpers/office-host";
import { $, bootPane, importConfig, sleep } from "./helpers/pane-boot";

/**
 * AN UNGROUPED CHART WHOSE PARTS TAG NEVER LANDED DUPLICATED ON EVERY UPDATE, AND SAID "Done.".
 *
 * An ungrouped chart is its anchor plus the shapes only the anchor's `POWERCHART_PARTS` tag names.
 * The draw writes config and parts in one sync; when the host refuses it (`strictTags`,
 * `refuseTagWrites` 1 or 2) the settle writes the config alone, and the chart came back re-editable
 * with no list. A clean Update then deleted the anchor and left the other 66 old shapes beside the new
 * chart: 134 shapes for one. Update must not delete shapes nobody listed, so the fix is to write the
 * list again at Insert, say so when it still cannot be written, and say at Update what was left.
 */
afterEach(() => {
  vi.unstubAllGlobals();
  faults.refuseGroups = 0;
  faults.strictTags = false;
  faults.refuseTagWrites = 0;
  faults.refuseTagNames = [];
});

const heat: ChartConfig = { ...sampleConfig("heatmap"), title: "t0" };
const wider: ChartConfig = { ...heat, title: "t1", width: 650 };

/** Insert the heatmap ungrouped (the host refuses to group), with the tag fault armed. */
async function insertUngrouped(arm: () => void) {
  const slide = makeSlide("s1");
  installHost([slide], [], slide);
  faults.refuseGroups = 100000;
  arm();
  const target = await insertSceneIntoSlide(buildChart(heat), { tagData: JSON.stringify(heat), left: 43, top: 28 });
  faults.refuseGroups = 0;
  faults.strictTags = false;
  faults.refuseTagWrites = 0;
  faults.refuseTagNames = [];
  const live = () => slide.created.filter((s) => !s.deleted);
  return { slide, target, live };
}

/** What one chart is worth on the slide after an Update, from a draw nothing went wrong in. */
async function cleanUpdatedCount(): Promise<number> {
  const { live } = await insertUngrouped(() => {});
  const found = (await listChartsInDeck()).charts[0];
  await updateChartInSlide(buildChart(wider), found.target, { tagData: JSON.stringify(wider) });
  return live().length;
}

describe("an ungrouped chart whose tag sync was refused", () => {
  const modes: [string, () => void][] = [
    ["strictTags", () => (faults.strictTags = true)],
    ["refuseTagWrites 1", () => (faults.refuseTagWrites = 1)],
    ["refuseTagWrites 2", () => (faults.refuseTagWrites = 2)],
  ];
  for (const [name, arm] of modes) {
    it(`gets its parts list written again, so an Update leaves one chart (${name})`, async () => {
      const clean = await cleanUpdatedCount();
      const { target, live } = await insertUngrouped(arm);
      const anchor = live().find((s) => s.tagStore.has(CHART_TAG));
      expect(anchor, "the settle wrote the config").toBeTruthy();
      expect(anchor!.tagStore.has(CHART_PARTS_TAG), "the anchor carries no list of the chart's parts").toBe(true);
      expect(target?.partsUnlisted).toBeUndefined();
      const found = (await listChartsInDeck()).charts[0];
      const next = await updateChartInSlide(buildChart(wider), found.target, { tagData: JSON.stringify(wider) });
      expect(live().length, "the old chart's shapes were left beside the new chart").toBe(clean);
      expect(next?.leftBehind).toBeUndefined();
    });
  }

  it("says the chart cannot be updated cleanly when the list cannot be written", async () => {
    const { target, live } = await insertUngrouped(() => (faults.refuseTagNames = [CHART_PARTS_TAG]));
    expect(
      live().some((s) => s.tagStore.has(CHART_TAG)),
      "the config still landed",
    ).toBe(true);
    expect(target?.partsUnlisted, "the insert reported nothing about a list it could not save").toBe(true);
    expect(target?.lost).toBeUndefined();
  });

  it("the pane's Insert status says an Update will leave the old shapes", async () => {
    const slide = makeSlide("s1");
    installHost([slide], [], slide);
    await bootPane();
    await importConfig(heat);
    faults.refuseGroups = 100000;
    faults.refuseTagNames = [CHART_PARTS_TAG];
    $("insert").click();
    await sleep(30);
    for (let i = 0; i < 600 && $<HTMLButtonElement>("insert").disabled; i++) await sleep(10);
    faults.refuseGroups = 0;
    faults.refuseTagNames = [];
    const note = $("host-note");
    expect(note.textContent).toMatch(/list of its shapes/);
    expect(note.textContent).toMatch(/leave the old shapes/);
    expect(note.className).toMatch(/err/);
  }, 30000);
});

describe("an Update of an ungrouped chart that carries no parts list", () => {
  /** A chart as an older build or a refused write leaves it: ungrouped, config on the anchor, no list. */
  async function unlistedChart() {
    const drawn = await insertUngrouped(() => {});
    const anchor = drawn.live().find((s) => s.tagStore.has(CHART_TAG))!;
    anchor.tagStore.delete(CHART_PARTS_TAG);
    return { ...drawn, anchor };
  }

  it("keeps the shapes nobody listed and says how many it left", async () => {
    const { target, live, anchor } = await unlistedChart();
    const others = (target!.partIds ?? []).length;
    expect(others).toBeGreaterThan(10);
    const found = (await listChartsInDeck()).charts[0];
    expect(found.target.partIds ?? []).toEqual([]);
    const next = await updateChartInSlide(buildChart(wider), found.target, { tagData: JSON.stringify(wider) });
    expect(live().includes(anchor), "the anchor is replaced").toBe(false);
    const stillThere = (target!.partIds ?? []).filter((id) => live().some((s) => s.id === id));
    expect(stillThere.length, "a shape nobody listed was deleted: it could be the user's").toBe(others);
    expect(next?.leftBehind, "the update said nothing about the shapes it could not take").toBe(others);
  });

  it("is said by the pane, not reported as plain success", async () => {
    const { slide, target } = await unlistedChart();
    const others = (target!.partIds ?? []).length;
    await bootPane();
    await importConfig(wider);
    const found = (await listChartsInDeck()).charts[0];
    const { updateChartOnSlide } = await import("../src/taskpane/update-chart");
    await updateChartOnSlide(wider, found.target, { width: wider.width ?? 0, height: wider.height ?? 0 });
    const note = $("host-note");
    expect(note.textContent).toContain(`${others} other old shapes could not be identified and were left on the slide`);
    expect(note.className).toMatch(/err/);
    expect(slide.created.filter((s) => !s.deleted).length).toBeGreaterThan(others);
  }, 30000);
});
