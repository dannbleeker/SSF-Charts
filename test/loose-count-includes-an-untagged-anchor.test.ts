// @vitest-environment jsdom
import { afterEach, describe, expect, it, vi } from "vitest";
import { buildChart } from "../src/core/chart";
import { sampleConfig } from "../src/core/samples";
import { shapesLeftIn, shapesLeftSentences } from "../src/taskpane/failed-draw";
import { faults, hostSlideSize, installHost, makeSlide, type FakeShape } from "./helpers/office-host";
import { $, bootPane, selectionListener, sleep } from "./helpers/pane-boot";

/**
 * THE COUNT OF LOOSE SHAPES LEFT OUT THE CHART'S ANCHOR, SO A SLIDE HELD ONE MORE PER CHART THAN THE NOTE SAID.
 *
 * A chart no group holds is its anchor plus the other shapes. `looseShapes` counts the others, which is right while the
 * anchor carries the chart's settings: the anchor IS the chart then, and the note says "N shapes could not be grouped with the
 * chart". When the host also refused the settings, the anchor is a loose shape like the rest, and a deck of 2 charts said
 * 40 over a slide that held 42. What the note says is what the user would count, from what is known: settings saved, the
 * count as it is; settings refused, one more per chart; settings not confirmed, "at least".
 */
afterEach(() => {
  vi.resetModules();
  vi.unstubAllGlobals();
  faults.refuseGroups = 0;
  faults.refuseTagWrites = 0;
  faults.groupHidesChildren = false;
});

const live = (s: FakeShape) => !s.deleted && s.type !== "group";
const tagged = (s: FakeShape) => s.tagStore.has("POWERCHART_CONFIG");
const said = (note: string) =>
  [...note.matchAll(/(\d+) shapes? could not be grouped/g)].reduce((n, m) => n + Number(m[1]), 0);

/** Two charts on one slide, then Same Scale with grouping refused and `writes` tag writes refused. */
async function sameScale(refuse: { groups: boolean; writes: number }) {
  const slide = makeSlide("s1");
  const ctx: any = installHost([slide], [], slide);
  const R = await import("../src/render/powerpoint");
  const cfgs: any[] = [
    { ...sampleConfig("stacked"), title: "One" },
    {
      ...sampleConfig("clustered"),
      title: "Two",
      data: { categories: ["a", "b", "c"], series: [{ name: "S", values: [900, 800, 700] }] },
    },
  ];
  for (const cfg of cfgs)
    await R.insertSceneIntoSlide(buildChart(cfg), { tagData: JSON.stringify(cfg), slideId: "s1", left: 20, top: 20 });
  await bootPane();
  ctx.presentation.setSelectedSlides(["s1"]);
  void selectionListener?.();
  await sleep(100);
  const before = new Set(slide.created);
  faults.refuseGroups = refuse.groups ? 100000 : 0;
  faults.refuseTagWrites = refuse.writes;
  ($("same-scale") as HTMLButtonElement).click();
  for (let i = 0; i < 400; i++) {
    await sleep(25);
    if (i > 4 && !$("host-note").className.includes("busy") && !($("insert") as HTMLButtonElement).disabled) break;
  }
  await sleep(300);
  const made = slide.created.filter((x: FakeShape) => !before.has(x) && live(x));
  return { note: $("host-note").textContent ?? "", made };
}

describe("Same Scale over charts the host would neither group nor tag", () => {
  it("counts the anchors too when every settings write was refused: what the slide holds loose", async () => {
    const { note, made } = await sameScale({ groups: true, writes: 100000 });
    expect(made.filter(tagged).length, "precondition: no anchor holds settings").toBe(0);
    expect(made.length, "precondition: the redraw left loose shapes").toBeGreaterThan(20);
    expect(said(note), note).toBe(made.length);
  }, 60000);

  it("counts the anchors out when the settings landed: the anchor is the chart (control)", async () => {
    // Same scale redraws chart by chart and only a chart whose own scale differs from the shared one: "Two" holds the maximum, so its axis
    // already is the shared one and it is left as it is; only "One" is drawn anew. Its anchor is the one anchor among the new shapes, and
    // it holds the settings when no write is refused (the old order drew both and refused the first three writes, which then hit other tags).
    const { note, made } = await sameScale({ groups: true, writes: 0 });
    const anchors = made.filter(tagged).length;
    expect(anchors, "precondition: the one redrawn chart's anchor holds its settings").toBe(1);
    expect(said(note), note).toBe(made.length - anchors);
  }, 60000);

  it("says nothing of loose shapes when nothing was refused (control)", async () => {
    const { note } = await sameScale({ groups: false, writes: 0 });
    expect(note).not.toMatch(/could not be grouped/);
  }, 60000);
});

describe("the sentence for a chart's loose shapes, from what is known of its anchor", () => {
  const ungrouped = { looseShapes: 23, looseUngrouped: true as const };

  it("settings saved: the anchor is the chart and is not counted (control)", () => {
    expect(shapesLeftSentences(ungrouped)).toEqual([
      "23 shapes could not be grouped and sit loose on the slide — move or delete them along with the rest.",
    ]);
  });

  it("settings refused: the anchor is one more loose shape, and they are all of it, so there is no rest", () => {
    expect(shapesLeftSentences({ ...ungrouped, lost: "no-config" })).toEqual([
      "24 shapes could not be grouped and sit loose on the slide — move or delete them together.",
    ]);
    expect(shapesLeftIn([{ ...ungrouped, lost: "no-config" }, {}])).toMatch(/^24 .* them together\.$/);
  });

  it("settings not confirmed: at least the others, and one is singular", () => {
    expect(shapesLeftSentences({ ...ungrouped, lost: "unknown-shape" })).toEqual([
      "At least 23 shapes could not be grouped and sit loose on the slide — move or delete them along with the rest.",
    ]);
    expect(shapesLeftSentences({ looseShapes: 1, looseUngrouped: true, lost: "unknown-shape" })).toEqual([
      "At least 1 shape could not be grouped and sits loose on the slide — move or delete it along with the rest.",
    ]);
  });

  it("a chart a group holds has its group for an anchor, which is never loose, whatever its settings did (control)", () => {
    expect(shapesLeftSentences({ looseShapes: 3, lost: "no-config" })).toEqual([
      "3 shapes could not be grouped and sit loose on the slide — move or delete them along with the rest.",
    ]);
  });

  it("a deck-wide run counts each chart by its own anchor, and one unconfirmed makes the total a minimum", () => {
    expect(shapesLeftIn([ungrouped, { ...ungrouped, lost: "no-config" }])).toBe(
      "47 shapes could not be grouped and sit loose on the slide — move or delete them along with the rest.",
    );
    expect(
      shapesLeftIn([
        { ...ungrouped, lost: "no-config" },
        { ...ungrouped, lost: "unknown-shape" },
      ]),
    ).toBe(
      "At least 47 shapes could not be grouped and sit loose on the slide — move or delete them along with the rest.",
    );
  });
});

describe("an Update of a chart the host then neither groups nor tags", () => {
  it("says the loose shapes it left, anchor included", async () => {
    const slides = [makeSlide("s1")];
    const ctx: any = installHost(slides);
    faults.groupHidesChildren = true;
    hostSlideSize.cx = 12192000;
    hostSlideSize.cy = 6858000;
    const R = await import("../src/render/powerpoint");
    R._resetSlideSizeCache();
    const cfg: any = JSON.parse(JSON.stringify(sampleConfig("clustered")));
    cfg.title = "A";
    const target: any = await R.insertSceneIntoSlide(buildChart(cfg), {
      tagData: JSON.stringify(cfg),
      slideId: "s1",
      left: 20,
      top: 20,
    });
    await bootPane();
    ctx.presentation.setSelectedSlides(["s1"]);
    slides[0].setSelectedShapes([target.shapeId]);
    void selectionListener?.();
    await sleep(60);
    $("load-selection").click();
    await sleep(250);
    expect($("insert").textContent, "precondition: bound to the chart").toBe("Update chart");
    const inp = [...document.querySelectorAll<HTMLInputElement>("#datasheet input, table input")].find((c) =>
      /^[0-9.]+$/.test(c.value),
    )!;
    inp.value = String(Number(inp.value) + 7);
    inp.dispatchEvent(new Event("input", { bubbles: true }));
    inp.dispatchEvent(new Event("change", { bubbles: true }));
    await sleep(120);
    const before = new Set(slides[0].created);
    faults.refuseGroups = 100000;
    faults.refuseTagWrites = 100000;
    $("insert").click();
    for (let i = 0; i < 3000; i++) {
      await sleep(15);
      if (i > 3 && !$("host-note").className.includes("busy") && !($("insert") as HTMLButtonElement).disabled) break;
    }
    await sleep(100);
    const note = $("host-note").textContent ?? "";
    const made = slides[0].created.filter((x: FakeShape) => !before.has(x) && live(x));
    expect(made.filter(tagged).length, "precondition: the new chart holds no settings").toBe(0);
    expect(said(note), note).toBe(made.length);
  }, 60000);
});

describe("Explode's note counts the anchor of the chart it drew the same way", () => {
  it("refused settings add the anchor; saved settings do not (control)", async () => {
    const { explodeSentences } = await import("../src/taskpane/explode");
    const left = { looseShapes: 23, looseUngrouped: true as const };
    expect(explodeSentences({ ...left, lost: "no-config" }).join(" ")).toMatch(/^24 shapes could not be grouped/);
    expect(explodeSentences(left).join(" ")).toMatch(/^23 shapes could not be grouped/);
  });
});
