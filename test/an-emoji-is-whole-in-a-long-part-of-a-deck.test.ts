import { expect, it } from "vitest";
import JSZip from "jszip";
import { buildDeckBase64 } from "../src/render/pptx-deck";
import { loadZipWriter } from "../src/render/zip-text";
import { buildChart } from "../src/core/chart";
import type { ChartConfig } from "../src/core/types";

/**
 * JSZip encodes a text in pieces of 16,384 units, and an emoji with a cut through it was written as two "�": on the slide, and in the
 * config tag the chart is reopened from. Every length of the title moves the cuts by one unit, so some of these had one through an emoji.
 */
it("whatever the title's length", async () => {
  const categories = Array.from({ length: 30 }, (_, i) => `📈😀🚀 row ${i}`);
  for (let n = 1; n <= 24; n++) {
    const cfg: ChartConfig = {
      kind: "clustered",
      width: 480,
      height: 300,
      horizontal: true,
      title: "T".repeat(n),
      data: { categories, series: [{ name: "S", values: categories.map((_, i) => i + 1) }] },
    };
    const deck = await buildDeckBase64([{ scene: buildChart(cfg), configJson: JSON.stringify(cfg).repeat(12) }]);
    const zip = await JSZip.loadAsync(deck.base64, { base64: true });
    for (const name of Object.keys(zip.files).filter((f) => f.endsWith(".xml")))
      expect((await zip.file(name)!.async("string")).includes("\uFFFD"), `${name}, title of ${n}`).toBe(false);
  }
}, 60_000);

it("text goes in as written, and base64 and bytes as before", async () => {
  const Zip = await loadZipWriter();
  const text = "x".repeat(16_383) + "😀tail";
  const zip = new Zip();
  zip.file("a.xml", text);
  zip.folder("in")!.file("b.xml", text);
  zip.file("c.bin", "aGVq", { base64: true });
  zip.file("d.bin", new Uint8Array([104, 101, 106]));
  const back = await JSZip.loadAsync(await zip.generateAsync({ type: "uint8array" }));
  expect(await back.file("a.xml")!.async("string")).toBe(text);
  expect(await back.file("in/b.xml")!.async("string")).toBe(text);
  expect(await back.file("c.bin")!.async("string")).toBe("hej");
  expect(await back.file("d.bin")!.async("string")).toBe("hej");
});
