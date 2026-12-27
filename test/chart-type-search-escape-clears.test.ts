// @vitest-environment jsdom
import { describe, expect, it } from "vitest";
import { installHost, makeSlide } from "./helpers/office-host";
import { $, bootPane, sleep } from "./helpers/pane-boot";

/**
 * Escape in the chart-type search box clears it and shows every type again (nit 5). It used to do nothing, so a search that
 * matched nothing had to be wiped by hand. Escape in an empty box, or one that is answering an input method, is not ours.
 */
const input = () => $("type-search-input") as HTMLInputElement;
const thumbs = () => [...document.querySelectorAll<HTMLElement>("#gallery .thumb")];
const shown = () => thumbs().filter((b) => b.style.display !== "none").length;
const type = async (text: string) => {
  input().value = text;
  input().dispatchEvent(new Event("input", { bubbles: true }));
  await sleep(20);
};
const key = (init: KeyboardEventInit & { keyCode?: number }) => {
  const e = new KeyboardEvent("keydown", { bubbles: true, cancelable: true, ...init });
  if (init.keyCode !== undefined) Object.defineProperty(e, "keyCode", { value: init.keyCode });
  input().dispatchEvent(e);
  return e;
};

describe("Escape in the chart-type search", () => {
  it("clears the box and shows every type again", async () => {
    installHost([makeSlide("s1")]);
    await bootPane();
    const all = thumbs().length;
    expect(all, "set-up: the gallery is drawn").toBeGreaterThan(10);
    await type("pie");
    expect(shown(), "set-up: the search narrows the gallery").toBeLessThan(all);
    const e = key({ key: "Escape" });
    expect(input().value).toBe("");
    expect(shown()).toBe(all);
    expect(e.defaultPrevented).toBe(true);
  });

  it("also shows the gallery again after a search that matched nothing", async () => {
    installHost([makeSlide("s1")]);
    await bootPane();
    await type("zzzz-no-such-chart");
    expect(shown()).toBe(0);
    expect($("type-noresult").style.display).toBe("");
    key({ key: "Escape" });
    expect(shown()).toBe(thumbs().length);
    expect($("type-noresult").style.display).toBe("none");
  });

  it("CONTROL: in an empty box it does nothing and is left for whatever else answers it", async () => {
    installHost([makeSlide("s1")]);
    await bootPane();
    const e = key({ key: "Escape" });
    expect(e.defaultPrevented).toBe(false);
  });

  it("CONTROL: an Escape that cancels an input-method composition is left to the input method", async () => {
    installHost([makeSlide("s1")]);
    await bootPane();
    await type("pie");
    const e = key({ key: "Escape", isComposing: true });
    expect(input().value).toBe("pie");
    expect(e.defaultPrevented).toBe(false);
    key({ key: "Escape", keyCode: 229 });
    expect(input().value).toBe("pie");
  });

  it("CONTROL: another key leaves the text alone", async () => {
    installHost([makeSlide("s1")]);
    await bootPane();
    await type("pie");
    key({ key: "Enter" });
    expect(input().value).toBe("pie");
  });
});

describe("the chart-type search", () => {
  it("finds a type by its other names, by what it draws, and with a word like chart after it", async () => {
    installHost([makeSlide("s1")]);
    await bootPane();
    const kinds = async (q: string) => {
      await type(q);
      return thumbs()
        .filter((b) => b.style.display !== "none")
        .map((b) => b.dataset.kind);
    };
    for (const [q, kind] of [
      ["bar", "clustered"],
      ["column", "stacked"],
      ["Donut", "doughnut"],
      ["box plot", "boxplot"],
      ["heat map", "heatmap"],
      ["bridge", "waterfall"],
      ["pareto", "combo"],
      ["gauge", "doughnut"],
      ["marimekko", "mekko"],
      ["spider", "radar"],
      ["bullet graph", "clustered"],
      ["pie chart", "pie"],
      ["Scatter plot", "scatter"],
    ])
      expect(await kinds(q), q).toContain(kind);
    expect(await kinds("pie chart")).toEqual(["pie"]);
    // Several words, a plural, a word grown together with "chart", and no hit in the middle of a word ("timeline").
    for (const [q, found] of [
      ["stacked column", ["stacked", "stacked100"]],
      ["Clustered bars", ["clustered"]],
      ["100% stacked column", ["stacked100"]],
      ["stacked area", ["area"]],
      ["line and bar", ["combo"]],
      ["piechart", ["pie"]],
      ["scatterplots", ["scatter"]],
      ["box & whisker", ["boxplot"]],
      ["water fall", ["waterfall"]],
      ["line", ["line", "combo"]],
      ["map", ["heatmap", "tilemap"]],
      // On the way to "pie chart" and "scatter plot": no flash of "no match".
      ["pie c", ["pie"]],
      ["pie char", ["pie"]],
      ["scatter pl", ["scatter"]],
      ["combination chart", ["combo"]],
      ["%", ["stacked100"]],
    ] as const)
      expect((await kinds(q)).sort(), q).toEqual([...found].sort());
    expect(await kinds("zebra")).toEqual([]);
    expect(await kinds("chart")).toHaveLength(thumbs().length);
  });
});
