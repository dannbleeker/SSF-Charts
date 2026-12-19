// @vitest-environment jsdom
import { afterEach, describe, expect, it, vi } from "vitest";
import { CHART_TAG, insertSceneIntoSlide } from "../src/render/powerpoint";
import { buildChart } from "../src/core/chart";
import { sampleConfig } from "../src/core/samples";
import type { ChartConfig } from "../src/core/types";
import { faults, installHost, makeSlide } from "./helpers/office-host";
import { $, bootPane, importConfig, sleep } from "./helpers/pane-boot";

/**
 * AN INSERT THAT HANDS BACK NO TARGET, WITH THE CHART ON THE SLIDE, HAD NOTHING TRUE TO SAY.
 *
 * When the host will not read where the new shape landed (`refuseIdLeftTopLoads` 2: the read inside the
 * tag sync and the read-back after it), `insertSceneIntoSlide` has no id to name the chart by and
 * returns null. Two charts end up there, and the pane printed the same green "Done." for both:
 *
 *   - the config tag landed: the chart is on the slide and can be selected and edited. "Done." is true.
 *   - the config tag did not land either (the host refuses the tag write too): the chart is on the slide
 *     and is NOT an SSF chart, and with no id there is nothing the settle can write the tag onto. "Done."
 *     was a lie, and the loss was only ever reported for a chart that came back WITH an id.
 */
afterEach(() => {
  vi.unstubAllGlobals();
  faults.refuseIdLeftTopLoads = 0;
  faults.refuseTagNames = [];
});

const cfg: ChartConfig = { ...sampleConfig("clustered"), title: "t0" };
const live = (slide: ReturnType<typeof makeSlide>) => slide.created.filter((s) => !s.deleted);

async function paneInsert(arm: () => void) {
  const slide = makeSlide("s1");
  installHost([slide]);
  await bootPane();
  await importConfig(cfg);
  arm();
  $("insert").click();
  await sleep(30);
  for (let i = 0; i < 600 && $<HTMLButtonElement>("insert").disabled; i++) await sleep(10);
  faults.refuseIdLeftTopLoads = 0;
  faults.refuseTagNames = [];
  return { slide, note: $("host-note") };
}

describe("an Insert the renderer could not name", () => {
  it("still draws a chart the pane can re-open when only the position read is refused", async () => {
    const slide = makeSlide("s1");
    installHost([slide], [], slide);
    faults.refuseIdLeftTopLoads = 2;
    const target = await insertSceneIntoSlide(buildChart(cfg), { tagData: JSON.stringify(cfg), left: 20, top: 20 });
    expect(target, "no id was read back, so there is nothing to name the chart by").toBeNull();
    expect(
      live(slide).some((s) => s.tagStore.has(CHART_TAG)),
      "the chart carries its config",
    ).toBe(true);
  });

  it("shows a success in the pane when the chart is on the slide and editable", async () => {
    const { slide, note } = await paneInsert(() => (faults.refuseIdLeftTopLoads = 2));
    expect(live(slide).some((s) => s.tagStore.has(CHART_TAG))).toBe(true);
    expect(note.textContent, "the pane printed nothing about a chart that is on the slide").toBeTruthy();
    expect(note.className).toMatch(/ok/);
  }, 30000);

  it("says the chart cannot be re-opened when it is on the slide with no config and no id", async () => {
    const { slide, note } = await paneInsert(() => {
      faults.refuseIdLeftTopLoads = 2;
      faults.refuseTagNames = [CHART_TAG];
    });
    expect(live(slide).length, "the chart is on the slide").toBeGreaterThan(0);
    expect(
      live(slide).some((s) => s.tagStore.has(CHART_TAG)),
      "and carries no config",
    ).toBe(false);
    expect(note.textContent, "green success over a chart the pane can never open again").toMatch(
      /would not save its settings/,
    );
    expect(note.className).toMatch(/err/);
  }, 30000);
});
