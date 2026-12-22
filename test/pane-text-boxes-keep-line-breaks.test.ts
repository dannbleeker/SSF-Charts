// @vitest-environment jsdom
import { describe, expect, it } from "vitest";
import { installHost, makeSlide } from "./helpers/office-host";
import { sampleConfig } from "../src/core/samples";
import { $, bootPane, exportCfg, importConfig, optionLabel, typeInto } from "./helpers/pane-boot";

const boxIn = (label: string) => optionLabel(label).querySelector<HTMLInputElement>("input[type=text]")!;

describe("single-line text boxes carry a line break they cannot hold", () => {
  it("a loaded two-line footnote, axis title, suffix and title survive a keystroke", async () => {
    installHost([makeSlide("s1")]);
    await bootPane();
    const base: any = sampleConfig("clustered");
    await importConfig({
      ...base,
      title: "Q3\nresults",
      footnote: "Source:\nERP",
      valueAxisTitle: "€\nm",
      numberFormat: { ...(base.numberFormat ?? {}), suffix: "m\nEUR" },
    });
    expect(exportCfg().footnote).toBe("Source:\nERP");

    for (const [label, key, text] of [
      ["Footnote", "footnote", "Source:\nERP"],
      ["Axis title", "valueAxisTitle", "€\nm"],
    ] as const) {
      const box = boxIn(label);
      expect(box.value, `${label} shows the break as a visible glyph`).not.toBe(text.replace("\n", ""));
      await typeInto(box, box.value + "!");
      expect(exportCfg()[key], `${label} after a keystroke`).toBe(text + "!");
    }
    const suffix = optionLabel("Labels: decimals").querySelectorAll<HTMLInputElement>("input[type=text]")[0];
    await typeInto(suffix, suffix.value + "!");
    expect(exportCfg().numberFormat.suffix).toBe("m\nEUR!");

    const title = $("chart-title") as HTMLInputElement;
    await typeInto(title, title.value + "!");
    expect(exportCfg().title).toBe("Q3\nresults!");
  });
});
