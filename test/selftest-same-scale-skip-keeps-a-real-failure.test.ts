// @vitest-environment jsdom
import { afterEach, describe, expect, it, vi } from "vitest";
import { installHost, makeSlide } from "./helpers/office-host";
import { runSelfTest, setSelfTestRasterizer } from "../src/taskpane/selftest";

// "unconfirmed-only": chart 1 never confirmed and lacks the scale; "plus-a-liar": chart 1 took the scale unconfirmed. "plus-a-liar": chart 2 also claims success
// and drew nothing, which is a real failure the unconfirmed chart must not hide.
let mode: "unconfirmed-only" | "plus-a-liar" = "unconfirmed-only";
let calls = 0;
vi.mock("../src/render/powerpoint", async (orig) => {
  const real = (await orig()) as { updateChartInSlide: (...a: unknown[]) => Promise<unknown> };
  return {
    ...(real as object),
    updateChartInSlide: async (s: unknown, t: unknown, o: unknown, answer?: { unconfirmed?: boolean }) => {
      if (!String((o as { tagData?: string })?.tagData).includes('"scale":{"max"'))
        return real.updateChartInSlide(s, t, o, answer);
      const n = calls++;
      if (n === 0) {
        // the host never said whether chart 1 took the scale: with the liar below it did (the counts then add up), alone it did not
        if (mode === "plus-a-liar") await real.updateChartInSlide(s, t, o);
        if (answer) answer.unconfirmed = true;
        return null;
      }
      if (n === 1 && mode === "plus-a-liar") return t;
      return real.updateChartInSlide(s, t, o, answer);
    },
  };
});
afterEach(() => vi.unstubAllGlobals());

async function sameScale() {
  calls = 0;
  installHost([makeSlide("s1")]);
  setSelfTestRasterizer(async () => "data:image/png;base64,UE5H");
  return (await runSelfTest("probe")).find((r) => r.name === "same scale across the deck")!;
}

describe("the Same Scale self-test skip", () => {
  it("does not hide a chart that answered and did not take the scale behind an unconfirmed one", async () => {
    mode = "plus-a-liar";
    const r = await sameScale();
    expect(r.skipped, r.detail).not.toBe(true);
    expect(r.ok).toBe(false);
  }, 120000);

  it("still skips when every chart without the scale is one the host would not confirm", async () => {
    mode = "unconfirmed-only";
    const r = await sameScale();
    expect(r.skipped, r.detail).toBe(true);
  }, 120000);
});
