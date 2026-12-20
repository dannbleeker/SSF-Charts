// @vitest-environment jsdom
import { afterEach, describe, expect, it, vi } from "vitest";
import { CHART_TAG } from "../src/render/powerpoint";
import { sampleConfig } from "../src/core/samples";
import type { ChartConfig } from "../src/core/types";
import { batchClauses } from "../src/taskpane/batch-insert";
import { faults, installHost, makeSlide } from "./helpers/office-host";
import { $, bootPane, importConfig, sleep } from "./helpers/pane-boot";

/**
 * AN INSERT WHOSE CONFIG TAG THE SLIDE WOULD NOT CONFIRM PRINTED A GREEN "Done.".
 *
 * With no id read back (`refuseIdLeftTopLoads` 1) the renderer asks the slide whether any new shape carries
 * the config. When that read itself throws (`tagsUndefinedOn` 2 or more: the shapes have no `tags`), the
 * answer is "could not tell", and it was recorded as "tagged" - so the pane said "Done." over a chart with
 * no config on it. Three answers are needed: untagged, unknown, tagged. Unknown says so, in red, without
 * claiming the chart is lost.
 */
afterEach(() => {
  vi.unstubAllGlobals();
  faults.refuseIdLeftTopLoads = 0;
  faults.tagsUndefinedOn = 0;
});

const cfg: ChartConfig = { ...sampleConfig("clustered"), title: "t0" };
const live = (slide: ReturnType<typeof makeSlide>) => slide.created.filter((s) => !s.deleted);

async function paneInsert(tagsUndefinedOn: number) {
  const slide = makeSlide("s1");
  installHost([slide]);
  await bootPane();
  await importConfig(cfg);
  faults.refuseIdLeftTopLoads = 1;
  faults.tagsUndefinedOn = tagsUndefinedOn;
  $("insert").click();
  await sleep(30);
  for (let i = 0; i < 600 && $<HTMLButtonElement>("insert").disabled; i++) await sleep(10);
  faults.refuseIdLeftTopLoads = 0;
  faults.tagsUndefinedOn = 0;
  return { slide, note: $("host-note") };
}

describe("an Insert whose settings the slide would not confirm", () => {
  for (const n of [2, 12]) {
    it(`tagsUndefinedOn ${n}: the pane says it could not confirm, in red, not "Done."`, async () => {
      const { slide, note } = await paneInsert(n);
      expect(live(slide).length, "the chart is on the slide").toBeGreaterThan(0);
      expect(note.textContent).not.toMatch(/^Done\./);
      expect(note.textContent, "nothing true was said about the settings").toMatch(/would not confirm its settings/);
      expect(note.textContent).toMatch(/Undo \(Ctrl\+Z\)/);
      expect(note.textContent, "unknown is not the untagged message").not.toMatch(/cannot re-open/);
      expect(note.className).toMatch(/err/);
    }, 30000);
  }

  it("tagsUndefinedOn 1 keeps saying what it said: no config on the slide, the pane cannot re-open it", async () => {
    // The draw's own tag write spends the one undefined answer, so the slide's read succeeds and finds none.
    const { slide, note } = await paneInsert(1);
    expect(live(slide).some((s) => s.tagStore.has(CHART_TAG))).toBe(false);
    expect(note.textContent).toMatch(/would not save its settings/);
    expect(note.textContent).not.toMatch(/would not confirm/);
    expect(note.className).toMatch(/err/);
  }, 30000);
});

describe("the batch clause for charts whose settings were not confirmed", () => {
  const base: Parameters<typeof batchClauses>[0] = {
    landed: 1,
    crowded: 0,
    skipped: [],
    stranded: 0,
    rescued: 0,
    degraded: 0,
    uneditable: 0,
    stopped: false,
  };

  it("is singular for one chart and plural for several, apart from the untagged clause", () => {
    const one = batchClauses({ ...base, unconfirmed: 1 }, 1).setback;
    expect(one).toMatch(/^1 chart went in, but PowerPoint would not confirm its settings/);
    const many = batchClauses({ ...base, landed: 3, unconfirmed: 3 }, 3).setback;
    expect(many).toMatch(/3 charts went in, but PowerPoint would not confirm their settings/);
    expect(many).not.toMatch(/not editable from the pane/);
  });
});
