// @vitest-environment jsdom
import { afterEach, expect, it, vi } from "vitest";
import { buildChart, DEFAULT_SIZE } from "../src/core/chart";
import type { ChartConfig } from "../src/core/types";
import { buildDeckBase64 } from "../src/render/pptx-deck";
import { slideSize } from "../src/render/slide-size";
import { _setBatchTimeoutForTest } from "../src/render/host-timing";
import { chartOnItsOwnSlideAsFile, replaceSlideWithDeck } from "../src/render/powerpoint";
import { installHost, makeSlide } from "./helpers/office-host";

/** The generated slide was handed over and the deck would not be counted: it may be there, so no fallback may draw the chart again. */
type Host = { run: (f: unknown) => Promise<unknown> };
const host = () => (globalThis as unknown as { PowerPoint: Host }).PowerPoint;
const cfg = {
  kind: "stacked",
  ...DEFAULT_SIZE,
  data: { categories: ["A", "B"], series: [{ name: "S1", values: [3, 4] }] },
} as ChartConfig;

afterEach(() => {
  vi.unstubAllGlobals();
  _setBatchTimeoutForTest(45_000);
});

/** Every run after the insert is refused. The insert is the run that calls `insertSlidesFromBase64`. */
function refuseAfterInsert() {
  const real = host().run.bind(host());
  let inserted = false;
  host().run = (f: unknown) => {
    if (inserted) return Promise.reject(new Error("GeneralException"));
    return real((async (context: { presentation: Record<string, unknown> }) => {
      const p = context.presentation;
      const insert = p.insertSlidesFromBase64 as (...a: unknown[]) => unknown;
      const spied = new Proxy(p, {
        get: (t, k) =>
          k === "insertSlidesFromBase64"
            ? (...a: unknown[]) => ((inserted = true), insert.apply(t, a))
            : (t as Record<string | symbol, unknown>)[k],
      });
      return (f as (c: unknown) => unknown)(
        new Proxy(context, { get: (t, k) => (k === "presentation" ? spied : Reflect.get(t, k)) }),
      );
    }) as never);
  };
}

it("a chart on its own slide is NaN slides, not none", async () => {
  installHost([makeSlide("s1")]);
  await slideSize();
  refuseAfterInsert();
  expect(await chartOnItsOwnSlideAsFile(buildChart(cfg), cfg)).toBeNaN();
});

it("a rebuilt slide is unread, not failed, and the original stays", async () => {
  const slides = [makeSlide("s1")];
  installHost(slides);
  const { base64 } = await buildDeckBase64(
    [{ scene: buildChart(cfg), title: "Chart", configJson: JSON.stringify(cfg) }],
    await slideSize(),
  );
  refuseAfterInsert();
  expect(await replaceSlideWithDeck("s1", base64, { shapeId: "none" })).toBe("unread");
});
