// @vitest-environment jsdom
import { describe, expect, it } from "vitest";
import { installHost, makeSlide } from "./helpers/office-host";
import { sampleConfig } from "../src/core/samples";
import { buildChart, clampDim } from "../src/core/chart";
import { bootPane, exportCfg, importConfig, sleep } from "./helpers/pane-boot";

// The engine builds at most 7199pt. A bigger number typed in the Width or Height box used to be stored raw, so the
// export, the shape tag and a saved template said 99999999999 while the chart was built at 7199.
describe("a width or height typed above the engine's maximum", () => {
  async function type(id: string, value: string) {
    const el = document.getElementById(id) as HTMLInputElement;
    el.value = value;
    el.dispatchEvent(new Event("input", { bubbles: true }));
    await sleep(150);
    return el;
  }
  async function boot() {
    installHost([makeSlide("s1")]);
    await bootPane();
    await importConfig(sampleConfig("clustered"));
  }

  it("is stored, exported and shown at the engine's maximum", async () => {
    await boot();
    const max = clampDim(1e9, 1);
    const w = await type("chart-w", "99999999999");
    const h = await type("chart-h", "88888");
    const cfg = exportCfg();
    expect(cfg.width).toBe(max);
    expect(cfg.height).toBe(max);
    expect(buildChart(cfg).width).toBe(cfg.width);
    expect(w.value).toBe(String(max));
    expect(h.value).toBe(String(max));
    await importConfig(cfg);
    expect(exportCfg().width).toBe(max);
  });

  it("a size in range is untouched, and a half-typed one is not rewritten under the caret", async () => {
    await boot();
    const w = await type("chart-w", "640");
    expect(exportCfg().width).toBe(640);
    expect(w.value).toBe("640");
    const part = await type("chart-w", "5");
    expect(part.value).toBe("5");
    expect(exportCfg().width).toBe(640);
  });
});
