// @vitest-environment jsdom
import { expect, it, vi } from "vitest";
import { buildTableScene } from "../src/core/elements";
import { installHost, makeSlide } from "./helpers/office-host";
import { $, bootPane, importConfig, sleep } from "./helpers/pane-boot";

vi.mock("../src/core/elements", async (actual) => {
  const real = await actual<typeof import("../src/core/elements")>();
  return { ...real, buildTableScene: vi.fn(real.buildTableScene) };
});

/** The grid shows a window of the sheet and the pane keeps all of it, so a table can be asked for with more cells than a slide holds. */
it("a table of the whole sheet is refused before it is built", async () => {
  const slide = makeSlide("s1");
  const ctx: any = installHost([slide], []);
  ctx.presentation.setSelectedSlides(["s1"]);
  await bootPane();
  const categories = Array.from({ length: 700 }, (_, c) => `C${c}`);
  const series = Array.from({ length: 200 }, (_, s) => ({ name: `S${s}`, values: categories.map((_c, c) => c + s) }));
  await importConfig({ kind: "stacked", data: { categories, series } } as any);
  $("table-insert").click();
  await sleep(300);
  expect($("host-note").textContent).toContain("131,072");
  expect(vi.mocked(buildTableScene)).not.toHaveBeenCalled();
  expect(slide.created.length).toBe(0);
}, 60000);
