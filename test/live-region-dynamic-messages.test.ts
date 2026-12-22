// @vitest-environment jsdom
import { afterAll, describe, expect, it, vi } from "vitest";
import { $, bootPane, selectionListener, sleep } from "./helpers/pane-boot";
import { installHost, makeSlide } from "./helpers/office-host";

const sel = vi.hoisted(() => ({ result: null as null | { configJson: string; target: unknown } }));
vi.mock("../src/render/powerpoint", async (importOriginal) => ({
  ...(await importOriginal<typeof import("../src/render/powerpoint")>()),
  loadChartFromSelection: vi.fn(async () => sel.result),
}));

afterAll(async () => {
  await sleep(250);
});

const chart = JSON.stringify({
  kind: "stacked",
  width: 480,
  height: 320,
  data: { categories: ["a", "b"], series: [{ name: "S", values: [1, 2] }] },
});

describe("messages that appear and disappear are announced", () => {
  it("'No chart type matches that search.' is a polite status region", async () => {
    installHost([makeSlide("s1")]);
    await bootPane();
    expect($("type-noresult").getAttribute("role")).toBe("status");
  });

  it("the selection banner is a polite status region", async () => {
    installHost([makeSlide("s1")]);
    await bootPane();
    expect($("selection-banner").getAttribute("role")).toBe("status");
  });

  it("the banner is touched when it appears, not again on every selection event that leaves it as it is", async () => {
    installHost([makeSlide("s1")]);
    await bootPane();
    sel.result = { configJson: chart, target: { slideId: "s1", shapeId: "sel-1", left: 0, top: 0 } };
    await selectionListener!();
    await sleep(10);
    expect($("selection-banner").style.display).toBe("");
    // Count the writes: an identical write is a mutation a live region may announce again, and jsdom does not
    // report it to a MutationObserver, so the setter is watched instead.
    const style = $("selection-banner").style;
    const proto = Object.getOwnPropertyDescriptor(Object.getPrototypeOf(style), "display")!;
    const writes: string[] = [];
    Object.defineProperty(style, "display", {
      configurable: true,
      get: () => proto.get!.call(style),
      set: (v: string) => {
        writes.push(v);
        proto.set!.call(style, v);
      },
    });
    for (let n = 0; n < 3; n++) {
      await selectionListener!();
      await sleep(10);
    }
    expect($("selection-banner").style.display).toBe("");
    expect(writes).toEqual([]);
  });
});
