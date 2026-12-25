// @vitest-environment jsdom
import { afterEach, describe, expect, it, vi } from "vitest";
import { buildChart } from "../src/core/chart";
import { sampleConfig } from "../src/core/samples";
import { faults, hostSlideSize, installHost, makeSlide } from "./helpers/office-host";
import type { FakeSlide } from "./helpers/office-host";
import { $, bootPane, sleep } from "./helpers/pane-boot";

/**
 * Every ending of Same scale (done, stalled, stopped) builds its note from the same clauses: how many charts were rescaled,
 * which of them lost their settings, which were left out, what the run left on the slide. A Stop dropped the lost-settings and
 * the skipped sentences, and a stall said which chart was not redrawn but not that the others were.
 */
const run = { stopAfter: 0, calls: 0 };
vi.mock("../src/render/powerpoint", async (importOriginal) => {
  const real = await importOriginal<typeof import("../src/render/powerpoint")>();
  return {
    ...real,
    updateChartsInSlides: async (...a: Parameters<typeof real.updateChartsInSlides>) => {
      run.calls++;
      if (run.stopAfter && run.calls === run.stopAfter + 1) real.requestStop();
      return real.updateChartsInSlides(...a);
    },
  };
});
afterEach(() => {
  faults.refuseTagNames = [];
  run.stopAfter = 0;
  run.calls = 0;
});

const press = async (id: string) => {
  $(id).click();
  for (let i = 0; i < 400; i++) {
    await sleep(20);
    if (i > 3 && !$("host-note").className.includes("busy") && !($("insert") as HTMLButtonElement).disabled) break;
  }
  await sleep(50);
  return $("host-note").textContent ?? "";
};

/** Charts of different scales, one per slide; `badTag` adds one more whose settings cannot be read. */
async function deck(count: number, badTag = false): Promise<FakeSlide[]> {
  const slides = Array.from({ length: count + (badTag ? 1 : 0) }, (_, i) => makeSlide(`s${i + 1}`));
  installHost(slides);
  hostSlideSize.cx = 12192000;
  hostSlideSize.cy = 6858000;
  const R = await import("../src/render/powerpoint");
  R._resetSlideSizeCache();
  for (let i = 0; i < slides.length; i++) {
    const cfg: any = JSON.parse(JSON.stringify(sampleConfig("clustered")));
    cfg.title = `C${i}`;
    for (const s of cfg.data.series) s.values = s.values.map((v: number) => v * (1 + i * 20));
    const bad = badTag && i === slides.length - 1;
    await R.insertSceneIntoSlide(buildChart(cfg), {
      tagData: bad ? JSON.stringify({ kind: "clustered", title: "Broken", data: null }) : JSON.stringify(cfg),
      slideId: `s${i + 1}`,
    });
  }
  await bootPane();
  return slides;
}

describe("a stopped Same scale", () => {
  it("says charts whose settings PowerPoint would not save are no longer editable, after the count and before Stopped", async () => {
    await deck(2);
    faults.refuseTagNames = ["POWERCHART_CONFIG"];
    run.stopAfter = 1;
    const said = await press("same-scale");
    expect(said).toMatch(/Rescaled 1 of 2 charts\./);
    expect(said).toMatch(/no longer editable from the pane/);
    expect(said.indexOf("no longer editable")).toBeLessThan(said.indexOf("Stopped"));
    expect(said.match(/no longer editable/g)).toHaveLength(1);
  }, 90000);

  it("says what it left out as unreadable, so '1 of 2' is not the whole deck", async () => {
    await deck(2, true);
    run.stopAfter = 1;
    const said = await press("same-scale");
    expect(said).toMatch(/Rescaled 1 of 2 charts\./);
    expect(said).toMatch(/Skipped 1 chart it could not read — Broken\./);
    expect(said.indexOf("Skipped")).toBeLessThan(said.indexOf("Stopped"));
  }, 90000);
});

describe("Same scale when one chart stalls and the others are rescaled", () => {
  const stallFirst = async (slides: FakeSlide[]) => {
    const created = slides[0].created;
    let pushes = 0;
    const realPush = created.push.bind(created) as (...a: unknown[]) => number;
    (created as unknown as { push: (...a: unknown[]) => number }).push = (...a) => {
      if (++pushes === 1) throw new Error("GeneralException: the host refused a queued command");
      return realPush(...a);
    };
  };

  it("says how many were rescaled", async () => {
    const slides = await deck(3);
    await stallFirst(slides);
    const said = await press("same-scale");
    expect(said, "set-up: the first chart did not stall").toMatch(/PowerPoint would not redraw 1 chart — C0\./);
    expect(said).toMatch(/Rescaled 2 of 3 charts\./);
  }, 90000);

  it("and with a Stop after the second chart says the count of those reached, once", async () => {
    const slides = await deck(3);
    await stallFirst(slides);
    run.stopAfter = 2;
    const said = await press("same-scale");
    expect(said, "set-up: the first chart did not stall").toMatch(/PowerPoint would not redraw 1 chart — C0\./);
    expect(said).toMatch(/Rescaled 1 of 3 charts\..*Stopped/);
    expect(said.match(/Rescaled/g)).toHaveLength(1);
  }, 90000);
});
