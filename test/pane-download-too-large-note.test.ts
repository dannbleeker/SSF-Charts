// @vitest-environment jsdom
import { afterAll, afterEach, describe, expect, it, vi } from "vitest";
import type { ChartConfig } from "../src/core/types";
import { installHost, makeSlide } from "./helpers/office-host";
import { $, bootPane, importConfig, sleep } from "./helpers/pane-boot";

afterAll(async () => {
  await sleep(250);
});
afterEach(async () => {
  vi.restoreAllMocks();
  (await import("../src/render/scene-limit")).useNodeEstimator();
});

const config = (): ChartConfig => ({
  kind: "line",
  width: 480,
  height: 320,
  title: "hostile",
  data: { categories: ["a", "b", "c"], series: [{ name: "S", values: [1, 2, 3] }] },
});

/**
 * Download SVG / PNG build the chart themselves, outside the preview's try/catch. For a chart past the size
 * bound the refusal used to escape the click handler as an uncaught exception: no note for the person, and
 * vitest reported unhandled errors (exit 1) for a file whose tests all passed.
 */
describe("Download SVG / PNG of a chart that is too large to draw", () => {
  it.each(["download", "download-png"])("%s shows the 'too large' note and builds no file", async (id) => {
    installHost([makeSlide("s1")]);
    await bootPane();
    (URL as unknown as { createObjectURL?: unknown }).createObjectURL ??= () => "blob:x";
    const create = vi.spyOn(URL, "createObjectURL").mockReturnValue("blob:x");
    await (await import("../src/render/scene-limit")).useNodeEstimator(() => 1e9);
    await importConfig(config());
    await sleep(300);
    // Anything but the download's own note would hide a missing one: clear what the preview wrote.
    $("host-note").textContent = "";
    const errors: unknown[] = [];
    const onError = (e: ErrorEvent) => {
      errors.push(e.error ?? e.message);
      e.preventDefault();
    };
    window.addEventListener("error", onError);
    try {
      $(id).click();
      await sleep(300);
    } finally {
      window.removeEventListener("error", onError);
    }
    expect(errors, "the click handler threw").toEqual([]);
    expect($("host-note").textContent).toMatch(/too large to draw/i);
    expect(create).not.toHaveBeenCalled();
  });
});
