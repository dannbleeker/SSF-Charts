// @vitest-environment jsdom
import { describe, expect, it } from "vitest";
import { installHost, makeSlide } from "./helpers/office-host";
import { sampleConfig } from "../src/core/samples";
import { bootPane, exportCfg, importConfig, sleep } from "./helpers/pane-boot";

// A width under 80, a height under 60 or an emptied box is ignored (the chart keeps its size), yet the number stayed
// in the box. Leaving the box (`change`) now shows the size in use; typing (`input`) never rewrites it.
describe("the Width and Height boxes on leaving them", () => {
  async function edit(id: string, value: string, event: "input" | "change") {
    const el = document.getElementById(id) as HTMLInputElement;
    el.value = value;
    el.dispatchEvent(new Event(event, { bubbles: true }));
    await sleep(100);
    return el;
  }
  async function boot() {
    installHost([makeSlide("s1")]);
    await bootPane();
    await importConfig(sampleConfig("clustered"));
  }

  it("put back the size in use when the typed one was too small or emptied", async () => {
    await boot();
    const was = exportCfg();
    await edit("chart-w", "30", "input");
    const w = await edit("chart-w", "30", "change");
    expect(exportCfg().width).toBe(was.width);
    expect(w.value).toBe(String(was.width));
    await edit("chart-h", "", "input");
    const h = await edit("chart-h", "", "change");
    expect(exportCfg().height).toBe(was.height);
    expect(h.value).toBe(String(was.height));
  });

  it("do not rewrite while typing, and keep a good size", async () => {
    await boot();
    const part = await edit("chart-w", "5", "input");
    expect(part.value).toBe("5");
    await edit("chart-w", "640", "input");
    const ok = await edit("chart-w", "640", "change");
    expect(ok.value).toBe("640");
    expect(exportCfg().width).toBe(640);
  });
});
