import JSZip from "jszip";
import { describe, expect, it } from "vitest";
import { buildChart } from "../src/core/chart";
import { buildDeckBase64 } from "../src/render/pptx-deck";
import { tagFirstShape } from "../src/render/ooxml";
import type { ChartConfig } from "../src/core/types";

describe("a slide with exactly one shape carries the chart's alt text", () => {
  const slide = (cNvPr: string) =>
    `<p:sld xmlns:p="p" xmlns:r="r"><p:cSld><p:spTree><p:nvGrpSpPr><p:cNvPr id="1" name=""/></p:nvGrpSpPr><p:grpSpPr></p:grpSpPr>` +
    `<p:sp><p:nvSpPr>${cNvPr}<p:nvPr/></p:nvSpPr></p:sp></p:spTree></p:cSld></p:sld>`;

  it("tagFirstShape writes an escaped descr on a shape without one", () => {
    const out = tagFirstShape(slide('<p:cNvPr id="2" name="Text 0"/>'), "rId7", `Sales < Plan & "x"`);
    expect(out).toContain(`name="PowerChart" descr="Sales &lt; Plan &amp; &quot;x&quot;"/>`);
  });

  it("a dollar sign and a line break in the text stay text", () => {
    const out = tagFirstShape(slide('<p:cNvPr id="2" name="Text 0"/>'), "rId7", "Over $1M, $& more\nNorth");
    expect(out).toContain(`descr="Over $1M, $&amp; more North"/>`);
  });

  it("every line-break character reads as a space, not as nothing (VT, FF, NEL, LS, PS)", () => {
    const out = tagFirstShape(
      slide('<p:cNvPr id="2" name="Text 0"/>'),
      "rId7",
      "a\u000bb\u000cc\u0085d\u2028e\u2029f\r\ng",
    );
    expect(out).toContain(`descr="a b c d e f g"/>`);
  });

  it("and keeps the alt text a shape already carries (the skill's picture has its own)", () => {
    const out = tagFirstShape(slide('<p:cNvPr id="2" name="Text 0" descr="mine"/>'), "rId7", "other");
    expect(out).toContain(`descr="mine"`);
    expect(out).not.toContain("other");
  });

  it("and adds the title to a shape that has a description of its own and no title", () => {
    const out = tagFirstShape(slide('<p:cNvPr id="2" name="Text 0" descr="mine"/>'), "rId7", "other", "Sales");
    expect(out).toContain(`descr="mine" title="Sales"`);
  });

  it("a titled all-zero pie in a deck has one shape and its description on it", async () => {
    const cfg: ChartConfig = {
      kind: "pie",
      width: 480,
      height: 300,
      title: "Share",
      data: { categories: ["A", "B"], series: [{ name: "S", values: [0, 0] }] },
    };
    const scene = buildChart(cfg);
    const built = await buildDeckBase64([{ scene, title: "Share", configJson: JSON.stringify(cfg), slot: 1 }]);
    const zip = await JSZip.loadAsync(built.base64, { base64: true });
    const slide = await zip.file("ppt/slides/slide1.xml")!.async("string");
    expect(slide).not.toContain("<p:grpSp>");
    expect(slide).toMatch(/<p:cNvPr id="\d+" name="PowerChart" descr="pie chart\. 1 data series: S\."/);
  }, 30_000);
});
