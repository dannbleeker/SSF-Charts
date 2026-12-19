import { afterEach, describe, expect, it, vi } from "vitest";
import { checkStyleFields } from "../src/taskpane/style-check";
import { displayHex } from "../src/taskpane/colour-display";

afterEach(() => vi.unstubAllGlobals());

function fakeCanvas() {
  const made = { n: 0 };
  class FakeCanvas {
    constructor() {
      made.n++;
    }
    getContext() {
      let fill = "#000000";
      return {
        get fillStyle() {
          return fill;
        },
        set fillStyle(v: unknown) {
          if (typeof v === "string" && /^(hsl|oklch)/.test(v)) fill = "#123456";
          else if (typeof v === "string" && v.startsWith("#")) fill = v;
        },
      };
    }
  }
  vi.stubGlobal("OffscreenCanvas", FakeCanvas);
  return made;
}

describe("colours read through a canvas, and a style's palette size", () => {
  it("many colours share one canvas", () => {
    const made = fakeCanvas();
    for (let i = 0; i < 200; i++) displayHex(`hsl(${i}, 50%, 50%)`);
    expect(made.n).toBeLessThanOrEqual(1);
  });
  it("a huge palette costs no canvases and is cut to 64 colours, and says so", () => {
    const made = fakeCanvas();
    const palette = Array.from({ length: 50_000 }, (_, i) => `hsl(${i % 360}, 50%, 50%)`);
    const r = checkStyleFields({ palette });
    expect(made.n).toBeLessThan(2);
    expect((r.style.palette as string[]).length).toBe(64);
    expect(r.trimmed).toBe(50_000);
    expect(r.dropped).toEqual([]);
  });
  it("64 colours are kept whole", () => {
    const palette = Array.from({ length: 64 }, () => "#1c5cab");
    const r = checkStyleFields({ palette });
    expect(r.style.palette).toEqual(palette);
    expect(r.trimmed).toBe(0);
  });
});
