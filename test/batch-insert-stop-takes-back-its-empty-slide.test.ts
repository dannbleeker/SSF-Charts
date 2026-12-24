// @vitest-environment jsdom
import { describe, expect, it, vi } from "vitest";
import { sampleConfig } from "../src/core/samples";
import { batchClauses, insertChartBatch } from "../src/taskpane/batch-insert";
import { installHost, makeSlide } from "./helpers/office-host";
import { bootPane } from "./helpers/pane-boot";

// A Stop after the batch had added a slide for a chart left that slide empty and said nothing; the single insert takes
// it back (`takeBackAddedSlide`) and says so. The batch does the same, and a loose-shape sentence follows the shape count.
vi.mock("../src/render/powerpoint", async (importOriginal) => {
  const real = await importOriginal<typeof import("../src/render/powerpoint")>();
  const { asStopped } = await import("../src/render/run-stop");
  return {
    ...real,
    insertSceneIntoSlide: async () => {
      real.requestStop();
      throw asStopped(new Error("Stopped."));
    },
  };
});

describe("a Stop during a batch's draw", () => {
  it("takes back the empty slide added for the chart and says so on the Stop", async () => {
    const slides = [makeSlide("s1")];
    installHost(slides);
    await bootPane();
    expect(slides).toHaveLength(1);
    let thrown: unknown;
    try {
      await insertChartBatch([sampleConfig("clustered") as never]);
    } catch (err) {
      thrown = err;
    }
    expect(thrown, "the Stop still ends the batch").toBeDefined();
    expect(String((thrown as Error).message)).toMatch(
      /slide that was added for the chart was empty and has been removed/,
    );
    expect(slides.filter((s) => !(s as { deleted?: boolean }).deleted)).toHaveLength(1);
  }, 30000);
});

describe("the loose-shape sentence of a batch", () => {
  const base = {
    landed: 1,
    uneditable: 1,
    crowded: 0,
    skipped: [],
    stranded: 0,
    rescued: 0,
    degraded: 0,
    stopped: false,
  };
  it("says 1 loose shape, not 1 loose shapes, and does not tell the person to delete 'those shapes'", () => {
    const said = batchClauses({ ...base, uneditableLoose: { charts: [1], shapes: 1 } }, 1).setback;
    expect(said).toContain("Chart 1 went in as 1 loose shape, and");
    expect(said).not.toMatch(/1 loose shapes|those shapes/);
  });
  it("counts the skipped charts in the plural form only when there are several", () => {
    const one = batchClauses(
      { ...base, landed: 0, uneditable: 0, skipped: [{ n: 1, title: "", why: "x" }] },
      1,
    ).setback;
    expect(one).toMatch(/^Skipped 1 chart — chart 1: x\./);
    const two = batchClauses(
      {
        ...base,
        landed: 0,
        uneditable: 0,
        skipped: [
          { n: 1, title: "", why: "x" },
          { n: 2, title: "", why: "y" },
        ],
      },
      2,
    ).setback;
    expect(two).toMatch(/^Skipped 2 charts — /);
  });
});
