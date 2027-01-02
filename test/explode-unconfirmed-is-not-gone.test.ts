// @vitest-environment jsdom
import { afterAll, beforeEach, describe, expect, it, vi } from "vitest";
import type { ChartConfig } from "../src/core/types";
import { installHost, makeSlide } from "./helpers/office-host";
import { $, bootPane, sleep } from "./helpers/pane-boot";

/**
 * EXPLODE READ "THE HOST COULD NOT CONFIRM THE CHART" AS "THE CHART IS GONE".
 *
 * An update answers `null` for a chart that is gone and, with `answer.unconfirmed`, for one the host could not be asked
 * about (nothing was touched). Explode took both for gone: it said "That chart is no longer on the slide" and let go of
 * the pane's target. It now says PowerPoint would not confirm the chart, that nothing was changed, and keeps its state.
 */
const host = { selected: null as unknown, unconfirmed: false, untouched: false, grouped: "not", groupAsks: 0 };
const target = { slideId: "s1", shapeId: "a1", left: 10, top: 10 };

vi.mock("../src/render/powerpoint", async (importOriginal) => {
  const real = await importOriginal<typeof import("../src/render/powerpoint")>();
  return {
    ...real,
    updateChartInSlide: async (
      _s: unknown,
      _t: unknown,
      _o: unknown,
      answer?: { unconfirmed?: boolean; untouched?: boolean },
    ) => {
      if (host.unconfirmed && answer) answer.unconfirmed = true;
      if (host.untouched && answer) {
        answer.untouched = true;
        return target;
      }
      return null;
    },
    canInsertSlidesFromBase64: () => false,
    loadChartFromSelection: async () => host.selected,
    anchorIsPicture: async () => true,
    readChartShapes: async () => {
      host.groupAsks++;
      return null;
    },
    heldChartInUserGroup: async () => host.grouped,
  };
});

afterAll(async () => {
  await sleep(250);
});
beforeEach(() => {
  host.unconfirmed = false;
  host.untouched = false;
  host.grouped = "not";
  host.groupAsks = 0;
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
async function explode(): Promise<string> {
  installHost([makeSlide("s1")]);
  await bootPane();
  $("explode").click();
  for (let i = 0; i < 600 && !/slide|Stopped/.test(noteText()); i++) await sleep(10);
  await sleep(50);
  return noteText();
}

describe("Explode of a picture known to be no group", () => {
  it("does not ask PowerPoint for its group, which refuses the whole read", async () => {
    (host.selected as { target: object }).target = { ...target, anchorIsNoGroup: true };
    host.unconfirmed = true;
    await explode();
    expect(host.groupAsks).toBe(0);
  });
});

describe("Explode of a chart the host could not confirm", () => {
  it("says it could not confirm the chart and never that it is gone", async () => {
    host.unconfirmed = true;
    const said = await explode();
    expect(said).not.toMatch(/no longer on the slide/);
    expect(said).toMatch(/would not confirm that chart is still on the slide/);
  });

  it("says a chart now inside a group you made needs ungrouping, not that it is gone", async () => {
    host.grouped = "held";
    const said = await explode();
    expect(said).toMatch(/inside a group you made — ungroup it first/);
    expect(said).not.toMatch(/no longer on the slide/);
  });

  it("says it could not confirm, and not gone, where your groups would not answer", async () => {
    host.grouped = "unknown";
    const said = await explode();
    expect(said).not.toMatch(/no longer on the slide/);
    expect(said).toMatch(/would not confirm that chart is still on the slide/);
  });

  it("still says gone when the chart really is gone", async () => {
    const said = await explode();
    expect(said).toMatch(/no longer on the slide/);
  });

  it("a Stop before the redraw began says nothing was changed, not that it exploded", async () => {
    host.untouched = true;
    const said = await explode();
    expect(said).not.toMatch(/Exploded/);
    expect(said).toMatch(/Stopped — nothing was changed: the chart on the slide is as it was/);
  });
});
