// @vitest-environment jsdom
import { afterAll, beforeEach, describe, expect, it, vi } from "vitest";
import type { ChartConfig } from "../src/core/types";
import { installHost, makeShape, makeSlide } from "./helpers/office-host";
import { $, bootPane, sleep } from "./helpers/pane-boot";

/**
 * EXPLODE ENDED "Failed: InvalidParam passed to GetItem(id) | code=5010 | debugInfo=..." OVER A SLIDE HOLDING ALL 40 SHAPES.
 *
 * Real PowerPoint for the web, 2026-12-23 (docs/evidence/redraw-batches-rollback-cold-listing-2026-12-23.txt, the Explode run): the redraw
 * landed, a read after it was refused with a 5010, and the pane printed the host's error and nothing about the slide. Which read it was
 * is not known (every statement the renderer reads a shape's fill with resolves by getItemOrNullObject); what matters is what the user is
 * told. An Explode that throws with no wreckage named now reads the slide in a context of its own and says what it holds, and the
 * host's text goes to the trace only.
 */
const host = { selected: null as unknown, thrown: "" };
const target = { slideId: "s1", shapeId: "a1", left: 10, top: 10 };

vi.mock("../src/render/powerpoint", async (importOriginal) => {
  const real = await importOriginal<typeof import("../src/render/powerpoint")>();
  return {
    ...real,
    updateChartInSlide: async () => {
      throw new Error(host.thrown);
    },
    canInsertSlidesFromBase64: () => false,
    loadChartFromSelection: async () => host.selected,
    anchorIsPicture: async () => true,
    readChartShapes: async () => ({ isGroup: false }) as never,
  };
});

afterAll(async () => {
  await sleep(250);
});
beforeEach(() => {
  host.thrown =
    'InvalidParam passed to GetItem(id) | code=5010 | debugInfo={"code":"5010","statement":"var shape = shapes.getItem(...);"}';
  host.selected = {
    configJson: JSON.stringify({
      kind: "stacked",
      title: "P",
      width: 400,
      height: 260,
      render: "image",
      data: { categories: ["A", "B", "C"], series: [{ name: "S", values: [1, 2, 3] }] },
    } satisfies ChartConfig),
    target,
  };
});

const noteText = () => $("host-note").textContent ?? "";
async function explode(shapesOnSlide: number): Promise<string> {
  const slide = makeSlide("s1");
  for (let i = 0; i < shapesOnSlide; i++)
    slide.created.push(makeShape("geometricShape", "rectangle", { left: i, top: 0, width: 5, height: 5 }));
  installHost([slide]);
  await bootPane();
  $("explode").click();
  for (let i = 0; i < 600 && !/slide|Failed|PowerPoint/.test(noteText()); i++) await sleep(10);
  await sleep(100);
  return noteText();
}

describe("Explode whose redraw threw after drawing", () => {
  it("says how many shapes the slide holds, and shows no host text", async () => {
    const said = await explode(40);
    expect(said).toMatch(/slide now holds 40 shapes/);
    // Shapes that sit loose are not a chart to the deck scan, but they are on the slide: "not there either" would be false.
    expect(said, "the shapes are on the slide, so it cannot say the rebuilt chart is not there").not.toMatch(
      /not there either/,
    );
    expect(said).toMatch(/Press Undo \(Ctrl\+Z\) to bring the picture back if it is not/);
    expect(said).not.toMatch(/debugInfo|5010|GetItem|statement/);
    expect(said, "it must not claim the chart was removed or exploded").not.toMatch(/removed|Exploded to native/);
  });

  it("an empty slide is counted too, and said", async () => {
    const said = await explode(0);
    expect(said).toMatch(/slide now holds 0 shapes/);
    expect(said).not.toMatch(/debugInfo|5010|GetItem/);
  });
});
