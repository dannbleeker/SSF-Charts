// @vitest-environment jsdom
import { afterEach, describe, expect, it } from "vitest";
import { faults, installHost, makeSlide } from "./helpers/office-host";
import { $, bootPane, importConfig, sleep } from "./helpers/pane-boot";

/**
 * A KPI tile with no label, value or delta, and a table whose every cell is blank, build scenes
 * that have nodes (a frame, rules) but no text in any. They drew an empty frame and `guard` closed
 * the press with "Done.". Only an empty process flow was refused.
 */
afterEach(() => {
  faults.groupHidesChildren = false;
});
const live = (slide: any) => slide.created.filter((s: any) => !s.deleted).length;
const setText = (id: string, v: string) => {
  ($(id) as HTMLInputElement).value = v;
  $(id).dispatchEvent(new Event("input", { bubbles: true }));
};
async function boot() {
  faults.groupHidesChildren = true;
  const slide = makeSlide("s1");
  const ctx: any = installHost([slide], []);
  ctx.presentation.setSelectedSlides(["s1"]);
  await bootPane();
  return slide;
}
const expectRefused = (slide: any, what: string) => {
  const note = $("host-note");
  expect(note.textContent, `${live(slide)} shapes drawn, no text in any`).toBe(
    `Nothing inserted — the ${what} is empty, so there is nothing to draw.`,
  );
  expect(note.className).toContain("err");
  expect(live(slide)).toBe(0);
};

describe("an element whose every text is blank", () => {
  for (const blank of ["", "   "]) {
    it(`KPI tile with label, value and delta ${blank ? "all spaces" : "empty"} is refused`, async () => {
      const slide = await boot();
      for (const id of ["kpi-label", "kpi-value", "kpi-delta"]) setText(id, blank);
      $("kpi-insert").click();
      await sleep(1500);
      expectRefused(slide, "KPI tile");
    }, 30000);
  }

  it("Table with every cell blank is refused", async () => {
    const slide = await boot();
    const rows = document.querySelectorAll("#datasheet tr").length;
    const cols = document.querySelectorAll("#datasheet tr:first-child input").length;
    for (let r = 0; r < rows; r++)
      for (let c = 0; c < cols; c++) {
        const el = document.querySelector<HTMLInputElement>(`#datasheet input[data-row="${r}"][data-col="${c}"]`)!;
        el.value = "";
        el.dispatchEvent(new Event("input", { bubbles: true }));
      }
    await sleep(50);
    $("table-insert").click();
    await sleep(1500);
    expectRefused(slide, "table");
  }, 30000);

  it("a table whose only cell with anything in it is a Harvey ball is drawn", async () => {
    const slide = await boot();
    await importConfig({
      kind: "clustered",
      data: { categories: ["[hb:0.5]"], series: [{ name: "", values: [null] }] },
    } as any);
    // The marked cell stands in the header row; the row of the unnamed series holds nothing to read.
    const name = document.querySelector<HTMLInputElement>('#datasheet input[data-row="1"][data-col="0"]')!;
    name.value = "";
    name.dispatchEvent(new Event("input", { bubbles: true }));
    $("table-insert").click();
    await sleep(1500);
    expect($("host-note").textContent).not.toContain("is empty");
    expect(live(slide)).toBeGreaterThan(0);
  }, 30000);

  const months = (n: number) => ({
    kind: "clustered",
    data: {
      categories: Array.from({ length: n }, (_, i) => `2024-${i + 1}`),
      series: [1, 2, 3].map((s) => ({ name: `Region ${s}`, values: Array.from({ length: n }, (_, i) => 100 + i * s) })),
    },
  });

  it("a table of too many columns is refused for that, not as empty", async () => {
    const slide = await boot();
    await importConfig(months(48) as any);
    $("table-insert").click();
    await sleep(1500);
    expect($("host-note").textContent).toContain("too many columns to read side by side");
    expect(live(slide)).toBe(0);
  }, 30000);

  it("a table with cells cut short says how many, and one that fits does not", async () => {
    const slide = await boot();
    faults.groupHidesChildren = false;
    await importConfig(months(26) as any);
    $("table-insert").click();
    await sleep(1500);
    expect($("host-note").textContent).toMatch(/^\d+ cells of the table are cut short or blank/);
    expect($("host-note").className).toContain("err");
    expect(live(slide)).toBeGreaterThan(0);
    await importConfig(months(6) as any);
    $("table-insert").click();
    await sleep(1500);
    expect($("host-note").textContent).not.toContain("cut short");
  }, 30000);

  it("a KPI tile with a value still inserts", async () => {
    const slide = await boot();
    faults.groupHidesChildren = false;
    setText("kpi-label", "");
    setText("kpi-value", "42");
    setText("kpi-delta", "");
    $("kpi-insert").click();
    await sleep(1500);
    expect($("host-note").textContent).not.toMatch(/^Nothing inserted/);
    expect(live(slide)).toBeGreaterThan(0);
  }, 30000);

  it("a Harvey ball, which has no text at all, still inserts", async () => {
    const slide = await boot();
    faults.groupHidesChildren = false;
    $("harvey-insert").click();
    await sleep(1500);
    expect($("host-note").textContent).not.toMatch(/^Nothing inserted/);
    expect(live(slide)).toBeGreaterThan(0);
  }, 30000);
});
