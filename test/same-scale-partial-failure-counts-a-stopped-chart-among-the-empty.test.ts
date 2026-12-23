// @vitest-environment jsdom
/**
 * Same Scale where one chart stalled and a second was Stopped mid-redraw after its delete, while a third was redrawn (so
 * the batch does not throw): the "PowerPoint would not redraw" note counts both emptied charts. The Stopped one used to be
 * left out of the count, so the note said 1 when 2 were gone.
 */
import { afterEach, describe, expect, it, vi } from "vitest";
import { wreck } from "../src/render/run-state";
import { requestStop, throwIfStopped } from "../src/render/run-stop";
import { faults, installHost, makeSlide } from "./helpers/office-host";
import { $, bootPane, sleep } from "./helpers/pane-boot";

const mode = { mock: null as null | "stall+stop" };
const target = (id: string) => ({ slideId: "s1", shapeId: id, left: 10, top: 10 });

vi.mock("../src/render/powerpoint", async (importOriginal) => {
  const real = await importOriginal<typeof import("../src/render/powerpoint")>();
  return {
    ...real,
    updateChartsInSlides: async (
      items: { target: { shapeId: string } }[],
      onFailed: (item: unknown, err: unknown) => void,
      ...rest: unknown[]
    ) => {
      if (!mode.mock) return (real.updateChartsInSlides as (...a: unknown[]) => unknown)(items, onFailed, ...rest);
      // CHANGED: Same scale asks about ONE CHART PER CALL (and takes a Stop between charts), so the three outcomes are three calls, in the
      // order the Stop allows: chart 1 is redrawn (so the run does not throw), chart 2 stalls after its delete, chart 3 is Stopped
      // mid-redraw after its delete. A call whose only chart failed throws, as the renderer does.
      const id = items[0].target.shapeId;
      if (id === "a1") return Object.defineProperty([target("a1")], "perItem", { value: [target("a1")] });
      if (id === "a2") {
        const first = wreck(
          new Error("GeneralException: the host refused"),
          true,
          target("a2"),
          { left: 10, top: 10 },
          [],
        );
        onFailed(items[0], first);
        throw first;
      }
      requestStop();
      let stopErr: unknown;
      try {
        throwIfStopped();
      } catch (e) {
        stopErr = e;
      }
      const stopped = wreck(stopErr, true, target("a3"), { left: 10, top: 10 }, []);
      onFailed(items[0], stopped);
      throw stopped;
    },
  };
});

vi.mock("../src/taskpane/chart-picture", async (orig) => ({
  ...((await orig()) as object),
  rasterizeScene: async () =>
    "iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mP8z8BQDwAEhQGAhKmMIQAAAABJRU5ErkJggg==",
}));
afterEach(() => {
  vi.unstubAllGlobals();
  mode.mock = null;
  faults.refuseShapeAdds = false;
  faults.refuseShapeAddsTimes = 0;
  faults.refuseShapeDelete = false;
});

const cfg = (title: string, values: number[]) => ({
  kind: "stacked",
  title,
  width: 400,
  height: 260,
  data: { categories: values.map((_, i) => `C${i}`), series: [{ name: "S", values }] },
});
const mk = (title: string, shapeId: string, values: number[]) => ({
  configJson: JSON.stringify(cfg(title, values)),
  target: { slideId: "s1", shapeId, left: 0, top: 0 },
});

describe("Same Scale: chart 1 is redrawn, chart 2 stalls, chart 3 is stopped mid-redraw", () => {
  it("still says both emptied charts are gone", async () => {
    installHost([makeSlide("s1")]);
    await bootPane();
    const deck = await import("../src/render/powerpoint");
    // drive through the real scan: put two tagged charts on the slide is heavy, so spy the scan instead
    vi.spyOn(deck, "listChartsInDeck").mockResolvedValue({
      charts: [mk("A", "a1", [1, 2, 3]), mk("B", "a2", [40, 50, 60]), mk("C", "a3", [5, 6, 7])],
      unread: 0,
      short: 0,
      tagsUnread: 0,
      slides: 1,
      nested: [],
    } as never);
    mode.mock = "stall+stop";
    $("same-scale").click();
    for (let i = 0; i < 300 && !/would not redraw/.test($("host-note").textContent ?? ""); i++) await sleep(10);
    await sleep(50);
    const text = $("host-note").textContent ?? "";
    expect(text).toMatch(/2 chart\(s\) are now empty/);
  }, 60000);
});
