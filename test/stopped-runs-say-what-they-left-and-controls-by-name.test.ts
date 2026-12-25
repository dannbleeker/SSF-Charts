// @vitest-environment jsdom
import { afterEach, describe, expect, it, vi } from "vitest";
import { buildChart } from "../src/core/chart";
import { sampleConfig } from "../src/core/samples";
import { markMayNotMatch } from "../src/render/run-state";
import { mayNotMatchSentences, sayNothingChanged, sayPressed, shapesLeftSentences } from "../src/taskpane/failed-draw";
import { faults, hostSlideSize, installHost, makeSlide } from "./helpers/office-host";
import { $, bootPane, sleep } from "./helpers/pane-boot";

/**
 * A Stop inside chart 2 of a Same scale said nothing of what chart 1 left on the slide, of the pane's own chart it moved or of
 * the settings it could not confirm; a stopped Insert batch said only how many went in; the "press again" advice named Update chart
 * whatever was pressed; and a message with no end mark ran into "Nothing was changed.".
 */
const run = {
  stopInCall: 0,
  calls: 0,
  patch: null as null | ((r: any[]) => void),
  stopBatchAfter: 0,
  batchThrow: false,
  batchCalls: 0,
};
vi.mock("../src/render/powerpoint", async (importOriginal) => {
  const real = await importOriginal<typeof import("../src/render/powerpoint")>();
  return {
    ...real,
    updateChartsInSlides: async (...a: Parameters<typeof real.updateChartsInSlides>) => {
      run.calls++;
      if (run.stopInCall && run.calls === run.stopInCall) {
        real.requestStop();
        const err = real.markUntouched(real.asStopped(new Error("Stopped.")), {
          slideId: a[0][0].target.slideId,
          mayRemain: 0,
        });
        a[1]?.(a[0][0], err);
        throw err;
      }
      const r = await real.updateChartsInSlides(...a);
      if (run.patch && run.calls === 1) run.patch(r as any[]);
      return r;
    },
    insertSceneIntoSlide: async (...a: Parameters<typeof real.insertSceneIntoSlide>) => {
      run.batchCalls++;
      if (run.batchThrow && run.batchCalls === run.stopBatchAfter + 1) {
        real.requestStop();
        throw real.asStopped(new Error("Stopped."));
      }
      const r = await real.insertSceneIntoSlide(...a);
      if (!run.batchThrow && run.stopBatchAfter && run.batchCalls === run.stopBatchAfter) real.requestStop();
      return r;
    },
  };
});
afterEach(() => {
  faults.refuseTagNames = [];
  Object.assign(run, { stopInCall: 0, calls: 0, patch: null, stopBatchAfter: 0, batchThrow: false, batchCalls: 0 });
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

async function deck(count: number) {
  const slides = Array.from({ length: count }, (_, i) => makeSlide(`s${i + 1}`));
  installHost(slides);
  hostSlideSize.cx = 12192000;
  hostSlideSize.cy = 6858000;
  const R = await import("../src/render/powerpoint");
  R._resetSlideSizeCache();
  for (let i = 0; i < count; i++) {
    const cfg: any = JSON.parse(JSON.stringify(sampleConfig("clustered")));
    cfg.title = `C${i}`;
    for (const s of cfg.data.series) s.values = s.values.map((v: number) => v * (1 + i * 20));
    await R.insertSceneIntoSlide(buildChart(cfg), { tagData: JSON.stringify(cfg), slideId: `s${i + 1}` });
  }
  await bootPane();
}

describe("a Same scale stopped inside the second chart's draw", () => {
  it("says what the first chart left on the slide, and that the chart being drawn is as it was", async () => {
    await deck(3);
    run.patch = (r) => {
      r[0].leftBehind = 2;
      r[0].leftBehindUnknown = true;
    };
    run.stopInCall = 2;
    const said = await press("same-scale");
    expect(said).toMatch(/^Rescaled 1 of 3 charts\./);
    expect(said, "what chart 1 left").toMatch(/old shapes|old shape/);
    expect(said).toMatch(/Stopped — the chart it was drawing is as it was\./);
    expect(said).not.toMatch(/nothing was changed/i);
  }, 90000);

  it("says the settings it could not confirm and the pane's own chart it lost, with a Stop inside the second chart", async () => {
    await deck(3);
    const R = await import("../src/render/powerpoint");
    const { state } = await import("../src/taskpane/pane-state");
    const scan = await R.listChartsInDeck();
    const first = (scan as any).charts?.[0] ?? (scan as any)[0];
    state.editTarget = (first.target ?? first) as never;
    run.patch = (r) => {
      r[0].lost = "unknown-shape";
    };
    run.stopInCall = 2;
    const said = await press("same-scale");
    expect(said).toMatch(/Rescaled 1 of 3 charts\./);
    expect(said).toMatch(/pane has lost track of it/);
  }, 90000);
});

describe("a stopped Insert batch", () => {
  const batch = async (n: number, first: unknown[] = []) => {
    installHost([makeSlide("s1")]);
    await bootPane();
    faults.refuseTagNames = ["POWERCHART_CONFIG"];
    ($("json-io") as HTMLTextAreaElement).value = JSON.stringify([
      ...first,
      ...Array.from({ length: n }, () => sampleConfig("clustered")),
    ]);
    return press("json-insert-batch");
  };
  it("between charts says how many went in and what those charts did not get", async () => {
    run.stopBatchAfter = 1;
    const said = await batch(3);
    expect(said).toMatch(/1 of 3 charts went in\./);
    expect(said).toMatch(/not editable from the pane/);
    expect(said.indexOf("not editable")).toBeLessThan(said.indexOf("Stopped"));
  }, 90000);
  it("before any chart went in still says what was skipped", async () => {
    run.batchThrow = true;
    const said = await batch(2, [{ kind: "no-such-kind", data: { categories: [], series: [] } }]);
    expect(said).toMatch(/Skipped 1 chart/);
    expect(said).toMatch(/Stopped/);
  }, 90000);
  it("inside a chart says the same", async () => {
    run.stopBatchAfter = 1;
    run.batchThrow = true;
    const said = await batch(3);
    expect(said).toMatch(/1 of 3 charts went in\./);
    expect(said).toMatch(/not editable from the pane/);
    expect(said.indexOf("not editable")).toBeLessThan(said.indexOf("Stopped"));
  }, 90000);
});

describe("notes that name the control to press again", () => {
  const mismatched = () => markMayNotMatch(new Error("x"), { state: "mixed", mayRemain: 0 } as never) as Error;
  it("names Update chart by default, and the control that was pressed otherwise", () => {
    expect(mayNotMatchSentences(mismatched())[0]).toContain("Press Update chart again (or Undo).");
    const same = mismatched();
    sayPressed(same, "Same scale");
    expect(mayNotMatchSentences(same)[0]).toContain("Press Same scale again (or Undo).");
    expect(mayNotMatchSentences(same, true)[0]).toContain("Press Same scale again (or Undo).");
    const ex = mismatched();
    sayPressed(ex, "Explode to native shapes");
    expect(mayNotMatchSentences(ex)[0]).toContain("Press Explode to native shapes again (or Undo).");
  });
});

describe("a message with no end mark", () => {
  it("is ended before 'Nothing was changed.'", () => {
    const e = new Error("Failed: host refused a queued command");
    sayNothingChanged(e);
    expect(e.message).toBe("Failed: host refused a queued command. Nothing was changed.");
    const withDetails = new Error("Failed: host refused | code=5010");
    sayNothingChanged(withDetails);
    expect(withDetails.message).toBe("Failed: host refused. Nothing was changed. | code=5010");
    const ended = new Error("That chart is gone.");
    sayNothingChanged(ended);
    expect(ended.message).toBe("That chart is gone. Nothing was changed.");
  });
});

describe("the pictures of several charts", () => {
  it("are not 'the picture', and are not a singular for several", () => {
    const one = shapesLeftSentences({ pictureLeft: 3 }, false).join(" ");
    expect(one).toContain("PowerPoint refused the picture and left 3 shapes of it");
    const many = shapesLeftSentences({ pictureLeft: 3 }, true).join(" ");
    expect(many).toContain("PowerPoint refused pictures and left 3 shapes of them on the slides");
    expect(many).not.toContain("the picture");
  });
});
