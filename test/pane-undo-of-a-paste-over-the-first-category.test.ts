// @vitest-environment jsdom
import { afterAll, beforeAll, describe, expect, it } from "vitest";
import { installHost, makeSlide } from "./helpers/office-host";
import { bootPane, exportCfg, importConfig, sleep } from "./helpers/pane-boot";

/**
 * A paste of another table over the first category is a `replace` change. Undoing the step that holds it has to follow the
 * same rule as every other structure step: move the fields as they are NOW by the inverse of the edit, and put the opening
 * total back. It used to take the snapshot path, which put back every index field as it stood before the step: an arrow
 * ticked since vanished, and a nudge the paste had moved stayed moved.
 */
const bridge = (series: { name: string; values: (number | null)[] }[], extra: object = {}) => ({
  kind: "waterfall",
  waterfall: { totalIndices: [0, 3] },
  data: { categories: ["Open", "Up", "Down", "Close"], series },
  ...extra,
});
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
const tickCagr = async () => {
  const label = [...document.querySelectorAll("label")].find((l) => l.textContent?.includes("CAGR arrow"))!;
  const cb = label.querySelector<HTMLInputElement>("input[type=checkbox]")!;
  cb.checked = true;
  cb.dispatchEvent(new Event("change", { bubbles: true }));
  await sleep(150);
};
const ebitda = { name: "EBITDA", values: [100, 30, -20, null] };

beforeAll(async () => {
  installHost([makeSlide("s1")]);
  await bootPane();
});
afterAll(async () => {
  await sleep(250);
});

describe("Ctrl+Z over a paste of another table", () => {
  it("keeps an arrow ticked since, and brings the opening total back (a row added by the paste)", async () => {
    await importConfig(bridge([ebitda]));
    await paste(0, 0, "\tJan\tFeb\tMar\tSum\nCash\t5\t6\t7\te\nExtra\t1\t2\t3\t4\n");
    expect(exportCfg().waterfall.totalIndices).toEqual([3]);
    await tickCagr();
    expect(exportCfg().decorations?.cagr, "premise").toBeTruthy();
    await key("z");
    expect(exportCfg().data.categories[0]).toBe("Open");
    expect(exportCfg().decorations?.cagr, "the arrow was wiped").toBeTruthy();
    expect(exportCfg().waterfall.totalIndices).toEqual([0, 3]);
    await key("y");
    expect(exportCfg().data.categories[0]).toBe("Jan");
    expect(exportCfg().waterfall.totalIndices).toEqual([3]);
  });

  it("keeps an arrow ticked since when the paste keeps the first category (the rule it has to match)", async () => {
    await importConfig(bridge([ebitda]));
    await paste(0, 0, "\tOpen\tFeb\tMar\tSum\nCash\t5\t6\t7\te\nExtra\t1\t2\t3\t4\n");
    await tickCagr();
    await key("z");
    expect(exportCfg().decorations?.cagr).toBeTruthy();
  });

  it("moves a nudge back that the paste's rename moved (Target becomes Plan, the same size)", async () => {
    await importConfig(
      bridge(
        [
          { name: "Target", values: [90, 25, -15, null] },
          { name: "EBITDA", values: [100, 30, -20, null] },
        ],
        { labelOffsets: { "legend-0": { dx: 4, dy: 4 } } },
      ),
    );
    await paste(0, 0, "\tJan\tFeb\tMar\tSum\nPlan\t90\t25\t-15\te\nEBITDA\t100\t30\t-20\te\n");
    expect(Object.keys(exportCfg().labelOffsets ?? {}), "premise: the paste moved it").toEqual(["legend-1"]);
    await key("z");
    expect(exportCfg().data.series[0].name).toBe("Target");
    expect(Object.keys(exportCfg().labelOffsets ?? {})).toEqual(["legend-0"]);
    expect(exportCfg().waterfall.totalIndices).toEqual([0, 3]);
  });
});
