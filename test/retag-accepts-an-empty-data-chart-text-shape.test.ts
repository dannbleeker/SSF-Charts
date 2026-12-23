// @vitest-environment jsdom
/**
 * `tagFirstShape` (ooxml.ts) names the lone text shape `PowerChart` for a chart with no data to draw (a pie, funnel, treemap or
 * violin with no categories), so the shape a retag meets there is a text box, or a geometric shape, with no fill. The retag's
 * shape check refused it, so such a chart that lost its config could never be made editable again. An UNFILLED text box or
 * geometric shape with no config is accepted now; a filled rectangle that holds no picture, a table, a line, a placeholder, any
 * other type, and anything already carrying a config stay refused. The slide itself is proved to be the run's own by
 * `proveSlide` before the check runs, which is what makes the name enough here.
 */
import { describe, expect, it } from "vitest";
import { planReconcile } from "../src/core/reconcile";
import { CHART_TAG, DEMO_SLOT_TAG } from "../src/render/chart-tags";
import { applyReconcilePlan, readAddedSlides } from "../src/render/deck-reconcile";
import { retagSlideChart } from "../src/render/settle";
import { faults, installHost, makeSlide, rawShape, type FakeSlide } from "./helpers/office-host";
import { proofOfSlide } from "./helpers/slide-proof";

/** The slide the helper below built: the retag is handed the proof of THAT slide, read back as it stands. */
let deck: FakeSlide[] = [];
const retag = async (tag: string) => retagSlideChart(0, tag, await proofOfSlide(deck));

/** A slide holding one shape named `PowerChart`, as the host reads a chart's lone text shape back. */
function lone(make: "text" | "rect") {
  const slide = makeSlide("s1");
  installHost([slide], [], slide);
  deck = [slide];
  const box = { left: 0, top: 0, width: 100, height: 40 };
  const sh =
    make === "text" ? slide.shapes.addTextBox("No data", box) : slide.shapes.addGeometricShape("rectangle", box);
  sh.name = "PowerChart";
  return { slide, sh };
}

describe("retag of a lone shape the empty-data chart leaves", () => {
  it("accepts an unfilled text box", async () => {
    const { sh } = lone("text");
    expect(await retag("CFG")).toBe(true);
    expect(sh.tagStore.get(CHART_TAG)).toBe("CFG");
  });

  it("accepts an unfilled geometric shape", async () => {
    const { sh } = lone("rect");
    sh.fill.clear();
    expect(await retag("CFG")).toBe(true);
    expect(sh.tagStore.get(CHART_TAG)).toBe("CFG");
  });

  it("accepts a text box the host calls TextBox", async () => {
    const { sh } = lone("text");
    // The fixture sets what the host REPORTS, on the shape behind the handle: through the handle it is a write to
    // a read-only member, which the offline host now refuses as the real one would.
    rawShape(sh).type = "TextBox";
    expect(await retag("CFG")).toBe(true);
    expect(sh.tagStore.get(CHART_TAG)).toBe("CFG");
  });

  it("refuses a FILLED rectangle that holds no picture", async () => {
    const { sh } = lone("rect");
    expect(await retag("CFG")).toBe(false);
    sh.fill.setSolidColor("#ff0000");
    expect(await retag("CFG")).toBe(false);
    expect(sh.tagStore.has(CHART_TAG)).toBe(false);
  });

  it("refuses a filled text box, and a text box holding a picture", async () => {
    const { sh } = lone("text");
    sh.fill.setSolidColor("#ff0000");
    expect(await retag("CFG")).toBe(false);
    sh.fill.setImage("AAAA");
    expect(await retag("CFG")).toBe(false);
    expect(sh.tagStore.has(CHART_TAG)).toBe(false);
  });

  it("refuses an unfilled shape that already carries a config", async () => {
    const { sh } = lone("text");
    sh.tags.add(CHART_TAG, "FOREIGN");
    expect(await retag("CFG")).toBe(false);
    expect(sh.tagStore.get(CHART_TAG)).toBe("FOREIGN");
  });

  for (const type of ["table", "line", "Placeholder", "chart", "smartArt", "freeform", "media", "unsupported"])
    it(`refuses an unfilled ${type}`, async () => {
      const { sh } = lone("text");
      rawShape(sh).type = type;
      sh.fillType = "NoFill";
      expect(await retag("CFG")).toBe(false);
      expect(sh.tagStore.has(CHART_TAG)).toBe(false);
    });

  it("refuses when the host never answers the fill", async () => {
    const { sh } = lone("text");
    faults.unansweredFillLoads = true;
    try {
      expect(await retag("CFG")).toBe(false);
    } finally {
      faults.unansweredFillLoads = false;
    }
    expect(sh.tagStore.has(CHART_TAG)).toBe(false);
  });
});

describe("the repair counts an empty-data chart as repaired, not refused", () => {
  it("retags the lone text shape of a claimed slide through applyReconcilePlan", async () => {
    const slide = makeSlide("s1");
    slide.tags.add(DEMO_SLOT_TAG, JSON.stringify({ i: 0, title: "Pie", run: "r1" }));
    slide.shapes.addTextBox("No data", { left: 0, top: 0, width: 100, height: 40 }).name = "PowerChart";
    installHost([slide]);
    const { snapshots } = await readAddedSlides(0, 1);
    const plan = planReconcile(snapshots, [{ slot: 0, title: "Pie", shapes: 1, chart: true }], { run: "r1" });
    expect(plan.actions.map((a) => a.kind)).toEqual(["retag"]);
    const out = await applyReconcilePlan(plan, () => "CFG", { left: 0, top: 0 }, snapshots);
    expect(out.refused).toBe(0);
    expect(out.applied.regrouped).toBe(1);
    expect(slide.created.find((s) => s.name === "PowerChart")!.tagStore.get(CHART_TAG)).toBe("CFG");
  });
});
