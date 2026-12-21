// @vitest-environment jsdom
import { afterAll, afterEach, describe, expect, it, vi } from "vitest";
import { readFileSync } from "node:fs";
import { bootPane, sleep, exportCfg, importConfig } from "./helpers/pane-boot";
import { installHost, makeSlide } from "./helpers/office-host";

/**
 * A `style` carried inside a chart config (JSON box, #c= link, a saved template, a deck's tag) is read the way a stored
 * style is: `applyConfig`, the one funnel, repairs it. A 200,000-colour palette or `fontSize: 1e9` there used to land in
 * the pane's state and in every inserted chart's tag, under a green "Done".
 */
afterAll(async () => {
  await sleep(250);
});
afterEach(() => {
  window.localStorage.clear();
  window.location.hash = "";
  vi.resetModules();
});

const enc = (o: unknown) => btoa(encodeURIComponent(JSON.stringify(o)));
const colours = (n: number) => Array.from({ length: n }, (_, i) => "#" + (i % 0xffffff).toString(16).padStart(6, "0"));
const chart = (style: unknown) => ({
  kind: "stacked",
  title: "T",
  data: { categories: ["A", "B"], series: [{ name: "S", values: [3, 4] }] },
  style,
});

describe("a style inside a chart config is repaired like a stored style", () => {
  it("a JSON box paste caps the palette, clamps the size, drops what is no style key and keeps what is usable", async () => {
    installHost([makeSlide("s1")]);
    await bootPane();
    await importConfig(
      chart({
        palette: colours(200_000),
        fontSize: 1e9,
        junk: "x".repeat(5000),
        text: "notacolor",
        fontFamily: "Georgia",
      }),
    );
    const c = exportCfg();
    expect(c.style?.palette?.length).toBe(64);
    expect(c.style?.fontSize).toBe(2000);
    expect(c.style?.junk).toBeUndefined();
    expect(c.style?.text).toBeUndefined();
    expect(c.style?.fontFamily).toBe("Georgia");
  }, 60000);

  it("a palette with one unreadable colour keeps the rest in place (the engine paints that slot with the default)", async () => {
    installHost([makeSlide("s1")]);
    await bootPane();
    await importConfig(chart({ palette: ["#112233", "notacolor", "#445566"] }));
    const pal = exportCfg().style?.palette as string[];
    expect(pal).toHaveLength(3);
    expect(pal[0]).toBe("#112233");
    expect(pal[1]).not.toBe("notacolor");
    expect(pal[2]).toBe("#445566");
  }, 60000);

  it("a #c= link is repaired the same way", async () => {
    installHost([makeSlide("s1")]);
    await bootPane();
    window.location.hash = "#c=" + enc(chart({ palette: colours(200_000), fontSize: 1e9 }));
    const parsed = new DOMParser().parseFromString(readFileSync("src/taskpane/taskpane.html", "utf8"), "text/html");
    parsed.querySelectorAll("script").forEach((s) => s.remove());
    document.body.innerHTML = parsed.body.innerHTML;
    vi.resetModules();
    const app = await import("../src/taskpane/app");
    await app.harnessReady;
    await sleep(60);
    const c = exportCfg();
    expect(c.style?.palette?.length).toBe(64);
    expect(c.style?.fontSize).toBe(2000);
  }, 60000);

  it("a chart read off a slide keeps a 70-colour palette and a size of 500, and is cut only at the safety caps", async () => {
    installHost([makeSlide("s1")]);
    await bootPane();
    const { applyConfig } = await import("../src/taskpane/apply-config");
    const { currentConfig } = await import("../src/taskpane/pane-state");
    const target = { slideId: "s1", shapeIds: [] } as never;
    applyConfig(chart({ palette: colours(70), fontSize: 500 }) as never, target);
    expect(currentConfig().style?.palette).toEqual(colours(70));
    expect(currentConfig().style?.fontSize).toBe(500);
    applyConfig(chart({ palette: colours(200_000), fontSize: 1e9 }) as never, target);
    expect(currentConfig().style?.palette?.length).toBe(4096);
    expect(currentConfig().style?.fontSize).toBe(2000);
  }, 60000);

  it("does not change the config it was handed", async () => {
    installHost([makeSlide("s1")]);
    await bootPane();
    const { applyConfig } = await import("../src/taskpane/apply-config");
    const cfg = chart({ palette: colours(100), fontSize: 1e9 });
    applyConfig(cfg as never, null);
    expect((cfg.style as { palette: string[] }).palette).toHaveLength(100);
    expect((cfg.style as { fontSize: number }).fontSize).toBe(1e9);
  }, 60000);
});
