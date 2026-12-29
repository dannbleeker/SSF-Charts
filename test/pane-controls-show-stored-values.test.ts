// @vitest-environment jsdom
import { describe, expect, it } from "vitest";
import { installHost, makeSlide } from "./helpers/office-host";
import { sampleConfig } from "../src/core/samples";
import { bootPane, importConfig, optionLabel } from "./helpers/pane-boot";

const selByText = (text: string) => optionLabel(text).querySelector("select")!;

describe("options controls show what the chart has", () => {
  it("Label content names a stored list that is not one of its presets, and keeps it", async () => {
    installHost([makeSlide("s1")]);
    await bootPane();
    const base: any = sampleConfig("stacked");
    await importConfig({ ...base, decorations: { ...base.decorations, labelContent: ["category"] } });
    const s = selByText("Label content");
    expect(
      s.selectedIndex,
      "select shows no option while labelContent=['category'] is in force",
    ).toBeGreaterThanOrEqual(0);
    expect(s.value).toBe("category");
  });

  it.each([
    ["Reverse", "reverse"],
    ["backwards", "sheet"],
  ])("Segment order shows the order in force for a stored %j", async (segmentOrder, shown) => {
    installHost([makeSlide("s1")]);
    await bootPane();
    await importConfig({ ...(sampleConfig("stacked") as any), segmentOrder });
    const s = selByText("Segment order");
    expect(s.selectedIndex).toBeGreaterThanOrEqual(0);
    expect(s.value).toBe(shown);
  });

  it("Axis break boxes never print 'undefined' or 'null' for a partial break", async () => {
    installHost([makeSlide("s1")]);
    await bootPane();
    for (const axisBreak of [{ from: 100 }, { to: 200 }, { from: null, to: null }, {}]) {
      await importConfig({ ...(sampleConfig("clustered") as any), axisBreak });
      const boxes = [...document.querySelectorAll<HTMLInputElement>("#options input[data-number-key]")].map(
        (b) => b.value,
      );
      expect(boxes.join("|"), JSON.stringify(axisBreak)).not.toMatch(/undefined|null|NaN|\[object/);
    }
    await importConfig({ ...(sampleConfig("clustered") as any), axisBreak: { from: 100 } });
    const from = document.querySelector<HTMLInputElement>('#options input[data-number-key="breakFrom"]')!;
    expect(from.value).toBe("100");
  });
});
