// @vitest-environment jsdom
import { afterAll, beforeAll, describe, expect, it } from "vitest";
import { installHost, makeSlide } from "./helpers/office-host";
import { bootPane, exportCfg, importConfig, sleep } from "./helpers/pane-boot";

/** A bridge's opening total (a first column with a value, drawn as a total) and a paste into the grid, through the pane. */
const bridge = {
  kind: "waterfall",
  waterfall: { totalIndices: [0, 3] },
  data: { categories: ["Open", "Up", "Down", "Close"], series: [{ name: "EBITDA", values: [100, 30, -20, null] }] },
};
const at = (r: number, c: number) =>
  document.querySelector<HTMLInputElement>(`#datasheet input[data-row="${r}"][data-col="${c}"]`)!;
const paste = async (r: number, c: number, text: string) => {
  const ev = new Event("paste", { bubbles: true, cancelable: true });
  Object.defineProperty(ev, "clipboardData", { value: { getData: () => text } });
  at(r, c).dispatchEvent(ev);
  await sleep(150);
};
const key = async (k: string) => {
  document.dispatchEvent(new KeyboardEvent("keydown", { key: k, ctrlKey: true, bubbles: true, cancelable: true }));
  await sleep(150);
};
const totals = () => exportCfg().waterfall.totalIndices;

beforeAll(async () => {
  installHost([makeSlide("s1")]);
  await bootPane();
});
afterAll(async () => {
  await sleep(250);
});

describe("a waterfall's opening total when a table is pasted", () => {
  it("stays when the same bridge comes with new numbers", async () => {
    await importConfig(bridge);
    expect(totals(), "premise").toEqual([0, 3]);
    await paste(0, 0, "\tOpen\tUp\tDown\tClose\nEBITDA\t120\t10\t-5\te\n");
    expect(exportCfg().data.series[0].values[0]).toBe(120);
    expect(totals()).toEqual([0, 3]);
  });

  it("stays when only the names of the categories are pasted", async () => {
    await importConfig(bridge);
    await paste(0, 1, "Start\tMore\n");
    expect(exportCfg().data.categories.slice(0, 2)).toEqual(["Start", "More"]);
    expect(totals()).toEqual([0, 3]);
  });

  it("goes when another table is pasted, and comes back with Ctrl+Z", async () => {
    await importConfig(bridge);
    await paste(0, 0, "\tJan\tFeb\tMar\tSum\nCash\t5\t6\t7\te\n");
    expect(totals()).toEqual([3]);
    await key("z");
    expect(exportCfg().data.categories[0]).toBe("Open");
    expect(totals()).toEqual([0, 3]);
    await key("y");
    expect(exportCfg().data.categories[0]).toBe("Jan");
    expect(totals()).toEqual([3]);
  });
});
