// @vitest-environment jsdom
import { describe, expect, it } from "vitest";
import { sampleConfig } from "../src/core/samples";
import { installHost, makeSlide } from "./helpers/office-host";
import { $, bootPane, sleep } from "./helpers/pane-boot";

/** An imported style is applied to every chart made, and Insert batch is one way of making them. */
describe("Insert batch and the style in force", () => {
  it("writes the imported style on each chart, under the chart's own", async () => {
    const ctx = installHost([makeSlide("s1")]) as unknown as { presentation: { slides: { items: unknown[] } } };
    const imported = JSON.stringify({ palette: ["#ff0000"], fontSize: 14 });
    await bootPane(() => localStorage.setItem("ssf-charts-style", imported));
    const chart = { ...sampleConfig("stacked"), style: undefined };
    $<HTMLTextAreaElement>("json-io").value = JSON.stringify([chart, { ...chart, style: { fontSize: 9 } }]);
    $("json-insert-batch").click();
    await sleep(30);
    for (let i = 0; i < 600 && $<HTMLButtonElement>("json-insert-batch").disabled; i++) await sleep(10);
    type Slide = { shapes: { items: { tagStore?: Map<string, string> }[] } };
    const written = (ctx.presentation.slides.items as Slide[])
      .flatMap((slide) => slide.shapes.items.map((shape) => shape.tagStore?.get("POWERCHART_CONFIG")))
      .filter((tag): tag is string => !!tag)
      .map((tag) => (JSON.parse(tag) as { style?: unknown }).style);
    expect(written).toContainEqual({ palette: ["#ff0000"], fontSize: 14 });
    expect(written).toContainEqual({ palette: ["#ff0000"], fontSize: 9 });
  }, 60000);
});
