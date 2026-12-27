// @vitest-environment jsdom
import { afterEach, expect, it } from "vitest";
import { hostSlideSize, installHost, makeSlide } from "./helpers/office-host";
import { $, bootPane, importConfig, sleep } from "./helpers/pane-boot";

const EMU = 12700;

afterEach(() => {
  hostSlideSize.cx = 960 * EMU;
  hostSlideSize.cy = 540 * EMU;
});

/** The box around what one press of `button` put on an empty slide of `width` by `height` points, and what the pane said. */
async function insert(button: string, width: number, height: number, rows = 4) {
  const slide = makeSlide("s1");
  const ctx: any = installHost([slide], []);
  hostSlideSize.cx = width * EMU;
  hostSlideSize.cy = height * EMU;
  ctx.presentation.setSelectedSlides(["s1"]);
  await bootPane();
  const series = Array.from({ length: rows - 1 }, (_, s) => ({ name: `P${s + 1}`, values: [s, s + 1, s + 2] }));
  await importConfig({ kind: "stacked", data: { categories: ["Q1", "Q2", "Q3"], series } } as any);
  if (button === "flow-insert") ($("flow-steps") as HTMLInputElement).value = "Plan, Build, Ship";
  $(button).click();
  await sleep(600);
  const made = slide.created as { left: number; top: number; width: number; height: number }[];
  return {
    left: Math.min(...made.map((s) => s.left)),
    right: Math.max(...made.map((s) => s.left + s.width)),
    top: Math.min(...made.map((s) => s.top)),
    foot: Math.max(...made.map((s) => s.top + s.height)),
    note: $("host-note").textContent!,
  };
}

/** Both were built 480 points wide and stood 195 points past the edge of a 9:16 slide under a green "Done.". */
it.each(["table-insert", "flow-insert"])(
  "%s is no wider than a portrait slide",
  async (button) => {
    const box = await insert(button, 405, 720);
    expect(box.left).toBeGreaterThanOrEqual(0);
    expect(box.right).toBeLessThanOrEqual(405.5);
    expect(box.note).toContain("Done.");
  },
  60000,
);

/** 40 rows are 539 points tall. They were put 18 points down, off the foot, and called taller than the 540 point slide. */
it("a table that only just fits the slide's height is put where it fits", async () => {
  const box = await insert("table-insert", 960, 540, 40);
  expect(box.top).toBeGreaterThanOrEqual(-0.5);
  expect(box.foot).toBeLessThanOrEqual(540.5);
  expect(box.note).not.toContain("taller than the slide");
}, 60000);
