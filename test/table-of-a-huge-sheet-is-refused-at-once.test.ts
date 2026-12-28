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
  expect($("host-note").textContent).toContain("the table needs more shapes than a slide can hold");
  expect(vi.mocked(buildTableScene)).not.toHaveBeenCalled();
  expect(slide.created.length).toBe(0);
}, 60000);

it("a table whose arrows make more shapes than a slide holds is refused in the table's own words", async () => {
  const slide = makeSlide("s1");
  const ctx: any = installHost([slide], []);
  ctx.presentation.setSelectedSlides(["s1"]);
  await bootPane();
  const nodes = Array.from({ length: 131_073 }, () => ({ kind: "text" as const, text: "a", x: 0, y: 0, w: 1, h: 1 }));
  vi.mocked(buildTableScene).mockReturnValueOnce({ width: 480, height: 300, nodes } as any);
  await importConfig({ kind: "stacked", data: { categories: ["A"], series: [{ name: "S", values: [1] }] } } as any);
  $("table-insert").click();
  await vi.waitFor(() =>
    expect($("host-note").textContent).toContain("the table needs more shapes than a slide can hold"),
  );
  expect(slide.created.length).toBe(0);
}, 60000);

it.each([
  [24, null],
  [37, null],
  [60, "taller than the slide"],
])(
  "a table of %i rows is shrunk to the slide, and says so where it cannot be",
  async (rows, said) => {
    const slide = makeSlide("s1");
    const ctx: any = installHost([slide], []);
    ctx.presentation.setSelectedSlides(["s1"]);
    await bootPane();
    const series = Array.from({ length: rows }, (_, s) => ({ name: `Product ${s + 1}`, values: [s, s + 1, s + 2] }));
    await importConfig({ kind: "stacked", data: { categories: ["Q1", "Q2", "Q3"], series } } as any);
    $("table-insert").click();
    await sleep(600);
    const note = $("host-note").textContent!;
    expect(note).not.toContain("No free room");
    const foot = Math.max(...slide.created.map((s: any) => s.top + s.height));
    if (said) expect(note).toContain(said);
    else {
      expect(foot).toBeLessThanOrEqual(540);
      expect(note).toContain("Done.");
    }
  },
  60000,
);
