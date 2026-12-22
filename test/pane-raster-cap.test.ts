// @vitest-environment jsdom
import { afterEach, describe, expect, it, vi } from "vitest";
import { readFileSync } from "fs";
import { rasterizeScene } from "../src/taskpane/chart-picture";
import { rasterSize } from "../src/taskpane/raster-size";

/**
 * The add-in's image mode and its PNG download rasterised at a flat 2x, so a scene of the engine's
 * 7199pt ceiling asked the browser for a 14398 x 14398 canvas (830 MB of RGBA). The skill caps it
 * (`rasterWidth` in skill/scripts/pptx-paint.mjs); the pane has to cap it the same way.
 */
afterEach(() => vi.unstubAllGlobals());

const $ = <T extends HTMLElement>(id: string) => document.getElementById(id) as T;

/** Stub the image decode and the canvas, and record the size every canvas was given. */
function stubCanvas(seen: { w: number; h: number }) {
  vi.stubGlobal(
    "Image",
    class {
      onload: () => void = () => {};
      set src(_v: string) {
        queueMicrotask(() => this.onload());
      }
    },
  );
  (URL as any).createObjectURL = () => "blob:x";
  (URL as any).revokeObjectURL = () => {};
  const real = document.createElement.bind(document);
  vi.spyOn(document, "createElement").mockImplementation(((tag: string) => {
    if (tag !== "canvas") return real(tag);
    const c: any = {
      getContext: () => ({ scale() {}, drawImage() {} }),
      toDataURL: () => "data:image/png;base64,AA",
      toBlob: (cb: (b: Blob) => void) => cb(new Blob(["x"])),
    };
    let w = 0;
    let h = 0;
    Object.defineProperty(c, "width", {
      get: () => w,
      set: (v) => {
        w = v;
        seen.w = v;
      },
    });
    Object.defineProperty(c, "height", {
      get: () => h,
      set: (v) => {
        h = v;
        seen.h = v;
      },
    });
    return c;
  }) as never);
}

describe("rasterSize", () => {
  it("is exactly 2x up to 2000pt on the longer side", () => {
    expect(rasterSize({ width: 720, height: 405 })).toEqual({ scale: 2, width: 1440, height: 810 });
    expect(rasterSize({ width: 2000, height: 100 })).toMatchObject({ scale: 2, width: 4000 });
  });
  it("keeps the longer side within 4000 px above that", () => {
    const s = rasterSize({ width: 7199, height: 3000 });
    expect(s.width).toBe(4000);
    expect(s.height).toBeLessThanOrEqual(4000);
    expect(rasterSize({ width: 100, height: 7199 }).height).toBe(4000);
  });
});

describe("the add-in's raster is capped like the skill's", () => {
  it("rasterizeScene does not make a 14398 x 14398 canvas of a 7199pt scene", async () => {
    const seen = { w: 0, h: 0 };
    stubCanvas(seen);
    await rasterizeScene({ width: 7199, height: 7199, nodes: [] } as never);
    expect(Math.max(seen.w, seen.h), `canvas ${seen.w}x${seen.h}`).toBeLessThanOrEqual(4000);
  });

  it("the PNG download does not either", async () => {
    window.history.replaceState({}, "", "/taskpane.html");
    const parsed = new DOMParser().parseFromString(readFileSync("src/taskpane/taskpane.html", "utf8"), "text/html");
    parsed.querySelectorAll("script").forEach((s) => s.remove());
    document.body.innerHTML = parsed.body.innerHTML;
    vi.resetModules();
    const app = await import("../src/taskpane/app");
    await app.harnessReady;
    ($("json-io") as HTMLTextAreaElement).value = JSON.stringify({
      kind: "stacked",
      width: 1e9,
      height: 1e9,
      data: { categories: ["A"], series: [{ name: "S", values: [1] }] },
    });
    $("json-import").click();
    const seen = { w: 0, h: 0 };
    stubCanvas(seen);
    $("download-png").click();
    await new Promise((r) => setTimeout(r, 20));
    expect(seen.w, "no canvas was made").toBeGreaterThan(0);
    expect(Math.max(seen.w, seen.h), `canvas ${seen.w}x${seen.h}`).toBeLessThanOrEqual(4000);
  });
});
