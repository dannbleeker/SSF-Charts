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

/** Everything `el` shows as text, and what it said at the instant its `display` was last set to "" (revealed). */
function watchReveal(el: HTMLElement) {
  const seen = { atReveal: null as string | null };
  const style = el.style;
  const proto = Object.getOwnPropertyDescriptor(Object.getPrototypeOf(style), "display")!;
  Object.defineProperty(style, "display", {
    configurable: true,
    get: () => proto.get!.call(style),
    set: (v: string) => {
      if (v === "") seen.atReveal = (el.textContent ?? "").replace(/\s+/g, " ").trim();
      proto.set!.call(style, v);
    },
  });
  return seen;
}

describe("a live region with static text is revealed first and written after, like #host-note", () => {
  it("the selection banner has no text at the moment it is revealed, and has it after", async () => {
    installHost([makeSlide("s1")]);
    sel.result = null; // a chart selected when the pane opens is offered at once
    await bootPane();
    const banner = $("selection-banner");
    const seen = watchReveal(banner);
    sel.result = { configJson: chart, target: { slideId: "s1", shapeId: "sel-1", left: 0, top: 0 } };
    await selectionListener!();
    await sleep(10);
    expect(banner.style.display).toBe("");
    // The button's label is not the announcement; the sentence is.
    expect(seen.atReveal, "the display was lifted").not.toBeNull();
    expect(seen.atReveal).toBe("Edit it");
    expect(banner.textContent).toMatch(/An SSF chart is selected on the slide\./);
  });

  it("'No chart type matches that search.' has no text at the moment it is revealed, and has it after", async () => {
    installHost([makeSlide("s1")]);
    await bootPane();
    const noRes = $("type-noresult");
    const seen = watchReveal(noRes);
    const input = $<HTMLInputElement>("type-search-input");
    input.value = "zzzz-no-such-type";
    input.dispatchEvent(new Event("input"));
    expect(noRes.style.display).toBe("");
    expect(seen.atReveal).toBe("");
    expect(noRes.textContent).toMatch(/No chart type matches that search\./);
  });
});
