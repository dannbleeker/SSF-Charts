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
      if (!reads.length) throw new SeveralChartsSelected(2);
      const next = reads.length > 1 ? reads.shift() : reads[0];
      if (next) throw next;
      return null;
    },
  };
});
/** What each click's read does, in order (the last one repeats): throw the error it holds, or find no chart when it holds null. */
const reads: (Error | null)[] = [];
afterEach(() => {
  vi.unstubAllGlobals();
  reads.length = 0;
});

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

  it("does not keep 'several' from an earlier click once a later click selects a plain shape", async () => {
    let handler: () => Promise<void> | void = () => {};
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
    const { SeveralChartsSelected } = await import("../src/render/several-charts");
    reads.push(new SeveralChartsSelected(2), null);
    const { awaitSelectedChart } = await import("../src/render/selection");
    const waiting = awaitSelectedChart(150, 60);
    await handler();
    await handler();
    expect(await waiting).toMatchObject({ chart: null, sawClick: true, readFailed: false, several: false });
  });
});
