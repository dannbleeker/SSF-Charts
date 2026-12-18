/**
 * Image mode rasterises a scene at 2x its point size. The engine lets a scene
 * be as large as 7199pt, so a config asking for that (width 1e9 is clamped to
 * it) made resvg allocate a 14398 x 14398 pixmap, 1.7 GB. The raster is capped.
 */
import { describe, expect, it } from "vitest";
import { Resvg } from "@resvg/resvg-js";
import { rasterWidth } from "../skill/scripts/pptx-paint.mjs";
import { buildChart, DEFAULT_SIZE } from "../src/core/chart";
import { sampleConfig } from "../src/core/samples";
import { sceneToSvg } from "../src/render/svg";

const MAX_SIDE = 4000;

function pixelsOf(png: Uint8Array): [number, number] {
  const v = new DataView(png.buffer, png.byteOffset, png.byteLength);
  return [v.getUint32(16), v.getUint32(20)];
}

describe("image-mode raster size", () => {
  it("keeps 2x for an ordinary chart", () => {
    expect(rasterWidth({ width: 720, height: 405 })).toBe(1440);
    expect(rasterWidth({ width: 1000.5, height: 500 })).toBe(2001);
  });

  it("caps the longer side of a scene at the engine's ceiling", async () => {
    const config = { ...DEFAULT_SIZE, ...sampleConfig("stacked"), width: 1e9, height: 1e9 };
    const scene = buildChart(config as never);
    expect(Math.max(scene.width, scene.height)).toBeGreaterThan(7000);
    const png = new Resvg(sceneToSvg(scene, { background: "#ffffff" }), {
      fitTo: { mode: "width", value: rasterWidth(scene) },
    })
      .render()
      .asPng();
    const [w, h] = pixelsOf(png);
    expect(Math.max(w, h)).toBeLessThanOrEqual(MAX_SIDE);
  }, 120_000);

  it("caps a tall narrow scene on its height", () => {
    const w = rasterWidth({ width: 100, height: 7199 });
    expect((w / 100) * 7199).toBeLessThanOrEqual(MAX_SIDE + 1);
  });
});
