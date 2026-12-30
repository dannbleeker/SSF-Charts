// @vitest-environment jsdom
import { afterEach, describe, expect, it, vi } from "vitest";
import { installHost, makeSlide } from "./helpers/office-host";
import { rescaleLossNote, rescaleShouldStop, runSelfTest, setSelfTestRasterizer } from "../src/taskpane/selftest";

/**
 * A CHART THE HOST WOULD NOT CONFIRM IS NOT A LOST CONFIG IN THE SAME SCALE SELF-TEST.
 *
 * The scenario counted an unconfirmed update as a loss: two of them read as "the host flipped at chart 1 of 8" and the
 * verdict was a failure, though nothing had been found missing. They are counted apart now, and where they account for
 * the charts that did not carry the scale the scenario is an inconclusive skip. Every update here answers "could not
 * confirm" and touches nothing, so that is every chart.
 */
vi.mock("../src/render/powerpoint", async (orig) => ({
  ...((await orig()) as object),
  updateChartInSlide: async (_s: unknown, _t: unknown, _o: unknown, answer?: { unconfirmed?: boolean }) => {
    if (answer) answer.unconfirmed = true;
    return null;
  },
}));
afterEach(() => vi.unstubAllGlobals());

describe("same scale across the deck, self-test, on a host that would not confirm the charts", () => {
  it("is an inconclusive skip, not a lost config or a flipped host", async () => {
    installHost([makeSlide("s1")]);
    setSelfTestRasterizer(async () => "data:image/png;base64,UE5H");
    const scale = (await runSelfTest("probe")).find((r) => r.name === "same scale across the deck")!;
    expect(scale.detail).not.toMatch(/lost its config|host flipped/);
    expect(scale.skipped, scale.detail).toBe(true);
  });

  it("still reads two real losses in a row as a flip", () => {
    const outcomes = ["no-config", "no-config"];
    expect(rescaleShouldStop(outcomes)).toBe(true);
    expect(rescaleLossNote(outcomes, 8)).toMatch(/host flipped at chart 1 of 8/);
  });

  it("says its for one chart lost and their for several", () => {
    expect(rescaleLossNote(["no-config"], 8)).toContain("lost its config");
    expect(rescaleLossNote(["no-config", undefined, "no-config"], 8)).toContain("lost their config");
  });
});
