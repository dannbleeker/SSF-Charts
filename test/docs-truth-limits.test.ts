import { afterEach, describe, expect, it } from "vitest";
import { readFileSync } from "node:fs";
import { buildAgendaScene, AGENDA_MAX_CHAPTERS } from "../src/core/agenda";
import { MAX_CATEGORIES, MAX_SERIES } from "../src/core/chart";
import { ZOrderPlan } from "../src/render/z-order";
import { MAX_SHEET_CELLS, windowOf } from "../src/taskpane/sheet-budget";
import { MAX_SHEET_COLS, MAX_SHEET_ROWS } from "../src/taskpane/clipboard-grid";

/**
 * Numbers a document or a comment states, derived from the code constants they describe. A sentence
 * that says "4 series of the full 4,096 categories" is read against the budget that decides it.
 */
const read = (p: string) => readFileSync(p, "utf8");
const manual = read("docs/MANUAL.md");
const wwk = read("docs/WHAT-WE-KNOW.md");

describe("the cells the datasheet shows", () => {
  it("3 series of the full 4,096 categories fit in the budget and 4 do not (the header row and name column are cells)", () => {
    expect(MAX_SHEET_CELLS).toBe(20_000);
    expect(windowOf(3 + 1, MAX_CATEGORIES + 1), "3 series").toBeNull();
    expect(windowOf(4 + 1, MAX_CATEGORIES + 1), "4 series").not.toBeNull();
  });
  it("48 series of 400 fit and 49 do not", () => {
    expect(windowOf(48 + 1, 400 + 1), "48 series").toBeNull();
    expect(windowOf(49 + 1, 400 + 1), "49 series").not.toBeNull();
  });
  it.each([
    ["docs/MANUAL.md", manual],
    ["src/taskpane/sheet-budget.ts", read("src/taskpane/sheet-budget.ts")],
  ])("%s states those numbers", (_, text) => {
    expect(text).toMatch(/3 series of the full 4,?096/);
    expect(text).toContain("48 series of 400");
    expect(text).not.toMatch(/\b4 series of the full 4,?096/);
    expect(text).not.toContain("50 series of 400");
  });
});

describe("a paste is bounded by the sheet, not by the cell it lands on", () => {
  it("the sheet's limit is the chart's plus the header row and name column, and the manual says it is not counted from the cell", () => {
    expect(MAX_SHEET_ROWS).toBe(MAX_SERIES + 1);
    expect(MAX_SHEET_COLS).toBe(MAX_CATEGORIES + 1);
    expect(manual).not.toContain("counted from the cell you paste into");
    expect(manual).toContain("not from the cell you paste into");
  });
});

describe("the z-order restore's syncs", () => {
  afterEach(() => delete (globalThis as { Office?: unknown }).Office);

  /** Syncs one slide costs when its redrawn chart does (`moves`) or does not need shapes put back in front of it. */
  async function syncsFor(moves: boolean): Promise<number> {
    let syncs = 0;
    const ctx = { sync: async () => void syncs++ } as never;
    const mk = (id: string) => ({ id, setZOrder() {} });
    const slide = { shapes: { items: [mk("old"), mk("u1"), mk("u2")], load() {} } } as never;
    (globalThis as { Office?: unknown }).Office = { context: { requirements: { isSetSupported: () => true } } };
    const plan = new ZOrderPlan();
    await plan.remember(ctx, "s1", () => slide);
    // After the redraw the new chart is on top of u1 and u2, or already below them.
    (slide as { shapes: { items: unknown[] } }).shapes.items = moves
      ? [mk("u1"), mk("u2"), mk("new")]
      : [mk("new"), mk("u1"), mk("u2")];
    plan.replacedChart(0, "s1", ["old"]);
    plan.nowStandsAs(0, ["new"]);
    await plan.restore(ctx);
    return syncs;
  }

  it("three syncs when shapes move (read before, read after, the moves), two when nothing does", async () => {
    expect(await syncsFor(true)).toBe(3);
    expect(await syncsFor(false)).toBe(2);
  });
  it.each([
    ["docs/WHAT-WE-KNOW.md", wwk],
    ["src/render/z-order.ts", read("src/render/z-order.ts")],
  ])("%s does not say one or two syncs per slide", (_, text) => {
    expect(text).not.toContain("one sync per slide");
    expect(text).not.toContain("two syncs per slide");
    expect(text).toMatch(/up to three syncs per (redrawn )?slide/);
  });
  it("the manifest's floor is above PowerPoint 1.8, so the manual has no older-host branch for z-order", () => {
    expect(read("manifest.xml")).toContain('Name="PowerPointApi" MinVersion="1.10"');
    expect(manual).not.toContain("PowerPoint 1.8 or newer; on an");
  });
});

describe("the agenda's row font", () => {
  it("is about 9pt (8.79) at the most chapters the pane takes, which is below 9, not 'reaches 9pt'", () => {
    expect(AGENDA_MAX_CHAPTERS).toBe(16);
    const scene = buildAgendaScene(
      Array.from({ length: AGENDA_MAX_CHAPTERS }, (_, i) => `Ch ${i + 1}`),
      { highlight: 0 },
    );
    const sizes = scene.nodes
      .filter((n) => n.kind === "text" && /^Ch /.test(n.text))
      .map((n) => (n as { fontSize: number }).fontSize);
    expect(sizes.length).toBe(16);
    expect(Math.min(...sizes)).toBeCloseTo(8.79, 2);
    expect(manual).not.toContain("16 rows is where its font reaches 9pt");
    expect(read("src/core/agenda.ts")).not.toContain("16 rows is where the font reaches 9pt");
  });
  it("the sync cost the notes quote is for chapter counts a user can reach", () => {
    expect(wwk).not.toMatch(/Cost \(fake host\): 1, 4,\s+25, 40 chapters/);
    expect(wwk).toContain("1, 4 and 16 chapters");
  });
});

describe("the Excel pane's note and manual agree with the window it reads", () => {
  it("the manual says a big selection is read from its top-left, not 'still generated'", () => {
    expect(manual).not.toContain("is still generated, and the note says how many the chart will use");
    expect(manual).toContain("is read only from its top-left");
  });
});

describe("source comments name code that exists", () => {
  it.each([
    ["src/render/tag-binding.ts", "settleByBinding"],
    ["src/core/layout/scatter.ts", "decorlessKind"],
    ["src/core/layout/column-totals.ts", "`slotX`"],
    ["src/core/layout/column-totals.ts", "`slotLen`"],
  ])("%s does not name %s", (file, name) => {
    expect(read(file)).not.toContain(name);
  });
});
