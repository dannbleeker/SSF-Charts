// @vitest-environment jsdom
/**
 * A KEY READ THE HOST DID NOT ANSWER IS "DID NOT ANSWER", NEVER "NOT A CHART".
 *
 * `configPresent` answers true, false, or undefined (the host never said). The selection reads kept only the shapes it
 * answered true for, so a chart whose key read went unanswered fell out of the selection and Edit said "The selection is
 * not an SSF chart", Explode "Select an inserted chart first", the banner hid itself, and Same Scale on a selection
 * rescaled the charts it did hear from as if they were all there were. Retrying worked, which is what the sentence now says.
 *
 * A chart that DID answer beside a shape that did not is refused the same way: the silent one may be a second chart, and
 * several charts are refused (owner's decision, 2026-12-24). A selection the host answered for in full that holds no chart
 * is still "not a chart".
 */
import { afterEach, beforeEach, describe, expect, it, vi } from "vitest";
import { CHART_TAG, listChartsInSelection, loadChartFromSelection } from "../src/render/powerpoint";
import { CHART_LOADED_MANUAL_NOTE, CHART_LOADED_NOTE } from "../src/taskpane/status";
import { faults, installHost, makeShape, makeSlide, userClicksShape, type FakeShape } from "./helpers/office-host";
import { $, bootPane, sleep } from "./helpers/pane-boot";

beforeEach(() => {
  vi.resetModules();
});
afterEach(() => {
  faults.unansweredTagLoads = 0;
  vi.restoreAllMocks();
  vi.unstubAllGlobals();
});

const CONFIG = JSON.stringify({
  kind: "pie",
  width: 480,
  height: 300,
  data: { categories: ["A", "B"], series: [{ name: "S", values: [1, 2] }] },
});
const NOT_ANSWERED =
  /^Could not read the selected chart's settings: PowerPoint did not answer for \d+ selected shapes?\. Try again\.$/;

/** `n` selected shapes: charts, except those listed in `plain`, which carry no settings at all. */
function selection(n: number, plain: number[] = []): FakeShape[] {
  const slide = makeSlide("s1");
  const shapes = Array.from({ length: n }, (_, i) => {
    const s = makeShape("geometricShape", "rectangle", { left: 10 + i * 70, top: 10, width: 50, height: 50 });
    if (!plain.includes(i)) s.tagStore.set(CHART_TAG, CONFIG);
    slide.created.push(s);
    return s;
  });
  installHost([slide], shapes, slide, (v) => v !== "1.8");
  return shapes;
}

describe("loadChartFromSelection", () => {
  it("a chart whose key read was not answered is a read that did not answer", async () => {
    selection(1);
    faults.unansweredTagLoads = 1;
    await expect(loadChartFromSelection()).rejects.toThrow(NOT_ANSWERED);
  });

  it("control: answered, the same chart is found", async () => {
    const [s] = selection(1);
    const found = await loadChartFromSelection();
    expect(found?.target.shapeId).toBe(s.id);
  });

  it("control: a selection the host answered for in full, with no chart in it, is still not a chart", async () => {
    selection(2, [0, 1]);
    expect(await loadChartFromSelection()).toBeNull();
  });

  it("a plain shape the host did not answer for may be the chart: that is not 'not a chart' either", async () => {
    selection(2, [0, 1]);
    faults.unansweredTagLoads = 1;
    await expect(loadChartFromSelection()).rejects.toThrow(NOT_ANSWERED);
  });

  it("one chart that DID answer beside a shape that did not is not taken for the only chart", async () => {
    selection(2);
    faults.unansweredTagLoads = 1;
    await expect(loadChartFromSelection()).rejects.toThrow(NOT_ANSWERED);
  });
});

describe("listChartsInSelection", () => {
  it("is refused whole when one selected shape did not answer, not read as the charts that did", async () => {
    selection(3);
    faults.unansweredTagLoads = 1;
    await expect(listChartsInSelection()).rejects.toThrow(NOT_ANSWERED);
  });

  it("control: answered, every chart is listed; a plain shape is not one", async () => {
    selection(3, [2]);
    const res = await listChartsInSelection();
    expect(res.charts).toHaveLength(2);
    expect(res.overBudget).toBe(0);
  });
});

describe("what the pane says", () => {
  /** The pane's note after `act`, and the selection's shape ids left as they were. */
  async function paneNote(act: () => Promise<void>): Promise<string> {
    const { createGuard } = await import("../src/taskpane/action-guard");
    await createGuard(document.createElement("button"))(act)();
    await sleep(30);
    return $("host-note").textContent ?? "";
  }

  it("Edit selected chart: tries again, and does not say the shape is not a chart", async () => {
    selection(1);
    await bootPane();
    faults.unansweredTagLoads = 1;
    const { doLoadSelection } = await import("../src/taskpane/selection-load");
    const note = await paneNote(() => doLoadSelection());
    expect(note).toMatch(/PowerPoint did not answer for 1 selected shape\. Try again\./);
    expect(note).not.toMatch(/not an SSF chart/);
  });

  it("Edit selected chart, control: answered, the chart loads", async () => {
    selection(1);
    await bootPane();
    const { doLoadSelection } = await import("../src/taskpane/selection-load");
    expect(await paneNote(() => doLoadSelection())).toBe(CHART_LOADED_MANUAL_NOTE);
  });

  it("Edit selected chart with Auto-update on says edits update the chart in place; off, to press Update chart", async () => {
    selection(1);
    await bootPane();
    const { doLoadSelection } = await import("../src/taskpane/selection-load");
    (document.getElementById("auto-update") as HTMLInputElement).checked = true;
    expect(await paneNote(() => doLoadSelection())).toBe(CHART_LOADED_NOTE);
  });

  it("Explode: says the read was not answered, and not 'select an inserted chart first'", async () => {
    selection(1);
    await bootPane();
    faults.unansweredTagLoads = 1;
    const { doExplode, paneAtPress } = await import("../src/taskpane/explode");
    const pressed = paneAtPress();
    const note = await paneNote(() => doExplode(pressed));
    expect(note).toMatch(/PowerPoint did not answer for 1 selected shape\. Try again\./);
    expect(note).not.toMatch(/Select an inserted chart first/);
  });

  it("Same Scale on a selection: refuses, and changes nothing", async () => {
    const shapes = selection(2);
    await bootPane();
    faults.unansweredTagLoads = 1;
    const { doSameScale } = await import("../src/taskpane/same-scale");
    const note = await paneNote(() => doSameScale("selection"));
    expect(note).toMatch(/PowerPoint did not answer for 1 selected shape\. Try again\./);
    for (const s of shapes) expect(s.tagStore.get(CHART_TAG), "settings untouched").toBe(CONFIG);
  });

  it("the banner stays as it was when the read did not answer, and is not hidden as if nothing were a chart", async () => {
    const [s] = selection(1);
    await bootPane();
    const banner = $("selection-banner");
    userClicksShape(s.id);
    await sleep(60);
    expect(banner.style.display, "control: the answered read offers the chart").toBe("");
    faults.unansweredTagLoads = 1;
    userClicksShape(s.id);
    await sleep(60);
    expect(banner.style.display, "an unanswered read hides nothing").toBe("");
  });
});
