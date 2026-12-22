// @vitest-environment jsdom
import { describe, expect, it } from "vitest";
import { installHost, makeSlide } from "./helpers/office-host";
import { sampleConfig } from "../src/core/samples";
import { displayHex } from "../src/taskpane/colour-display";
import { bootPane, exportCfg, importConfig } from "./helpers/pane-boot";

const swatches = () => [...document.querySelectorAll<HTMLInputElement>("#options .series-colors input[type=color]")];

describe("displayHex", () => {
  it("reads every spelling the chart draws, and nothing else", () => {
    expect(displayHex("#abc")).toBe("#aabbcc");
    expect(displayHex("#AABBCC")).toBe("#aabbcc");
    expect(displayHex("red")).toBe("#ff0000");
    expect(displayHex(" Red ")).toBe("#ff0000");
    expect(displayHex("rgb(10, 20, 200)")).toBe("#0a14c8");
    expect(displayHex("notacolor")).toBeNull();
    expect(displayHex(5)).toBeNull();
    expect(displayHex(undefined)).toBeNull();
  });
});

describe("series colour swatches", () => {
  it("show the colour the chart draws, and never rewrite the stored one", async () => {
    installHost([makeSlide("s1")]);
    await bootPane();
    const base: any = sampleConfig("clustered");
    const colours = ["#abc", "red", "notacolor"];
    const series = base.data.series.map((s: any, i: number) => ({ ...s, color: colours[i] }));
    await importConfig({ ...base, data: { ...base.data, series } });
    const sw = swatches().map((i) => i.value);
    expect(sw[0], "swatch for '#abc'").toBe("#aabbcc");
    expect(sw[1], "swatch for 'red'").toBe("#ff0000");
    // The stored colours come back out exactly as they went in.
    const out = exportCfg().data.series.map((s: any) => s.color);
    expect(out).toEqual(colours.slice(0, base.data.series.length));
  });
});
