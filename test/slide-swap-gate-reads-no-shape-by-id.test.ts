// @vitest-environment jsdom
import { afterEach, describe, expect, it, vi } from "vitest";
import { buildChart, DEFAULT_SIZE } from "../src/core/chart";
import type { ChartConfig } from "../src/core/types";
import { insertSceneIntoSlide, listChartsInDeck, slideHoldsOnlyChart } from "../src/render/powerpoint";
import { faults, installHost, makeSlide } from "./helpers/office-host";

/**
 * THE SWAP GATE PROVES THE LONE CHART THROUGH THE SLIDE'S OWN LISTING, NOT BY ID.
 *
 * The gate asked for the lone chart's draw nonce with a by-id lookup, the one thing the web host refuses, so on the host
 * the recovery ladder exists for the gate answered no and the user got a picture where the native rebuild was possible.
 * The nonce is now read off the collection's own item, in the listing's sync.
 */
afterEach(() => {
  vi.unstubAllGlobals();
  faults.refuseShapeById = false;
});
const PNG = "iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mP8z8BQDwAEhQGAhKmMIQAAAABJRU5ErkJggg==";
const cfg = {
  kind: "stacked",
  ...DEFAULT_SIZE,
  title: "Solo",
  data: { categories: ["A", "B"], series: [{ name: "S1", values: [3, 4] }] },
} as ChartConfig;

async function soloChart() {
  const slide = makeSlide("solo");
  installHost([slide], [], slide);
  await insertSceneIntoSlide(buildChart(cfg), {
    slideId: "solo",
    tagData: JSON.stringify(cfg),
    pictureBase64: PNG,
    left: 20,
    top: 20,
  });
  return (await listChartsInDeck()).charts[0].target;
}

describe("the slide swap gate on a host that refuses by-id lookups", () => {
  it("still offers the swap for the lone chart that is the target", async () => {
    const target = await soloChart();
    expect(target.nonce, "the scan carries a nonce").toBeTruthy();
    expect(await slideHoldsOnlyChart("solo", target)).toBe(true);
    faults.refuseShapeById = true;
    expect(await slideHoldsOnlyChart("solo", target)).toBe(true);
  });

  it("still refuses a lone chart whose nonce is not the target's", async () => {
    const target = await soloChart();
    faults.refuseShapeById = true;
    expect(await slideHoldsOnlyChart("solo", { ...target, nonce: "not-the-nonce" })).toBe(false);
  });
});
