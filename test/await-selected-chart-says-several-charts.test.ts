// @vitest-environment jsdom
import { afterEach, describe, expect, it, vi } from "vitest";

// Two charts selected is the host's ANSWER, and the person's to fix. The harness's wait for a click counted the throw as
// "the host did not answer".
vi.mock("../src/render/selection-read", async (importOriginal) => {
  const real = await importOriginal<typeof import("../src/render/selection-read")>();
  const { SeveralChartsSelected } = await import("../src/render/several-charts");
  return {
    ...real,
    loadChartFromSelection: async () => {
      throw new SeveralChartsSelected(2);
    },
  };
});
afterEach(() => vi.unstubAllGlobals());

describe("awaitSelectedChart", () => {
  it("reports several charts apart from a read the host never answered", async () => {
    let handler: () => void = () => {};
    vi.stubGlobal("Office", {
      EventType: { DocumentSelectionChanged: "sel" },
      context: {
        document: {
          addHandlerAsync: (_: string, h: () => void) => (handler = h),
          removeHandlerAsync: () => {},
        },
      },
    });
    vi.resetModules();
    const { awaitSelectedChart } = await import("../src/render/selection");
    const waiting = awaitSelectedChart(60, 60);
    handler();
    const out = await waiting;
    expect(out).toMatchObject({ chart: null, sawClick: true, readFailed: false, several: true });
  });
});
