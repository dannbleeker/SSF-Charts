// @vitest-environment jsdom
import { afterAll, beforeEach, describe, expect, it, vi } from "vitest";
import type { ChartConfig } from "../src/core/types";
import { installHost, makeSlide } from "./helpers/office-host";
import { $, bootPane, sleep } from "./helpers/pane-boot";

/**
 * EXPLODE SAID "EXPLODED TO NATIVE SHAPES" OVER SHAPES ITS REDRAW LEFT.
 *
 * Its redraw's group can hold only the shapes the host named (`looseShapes`: the rest sit beside it), and an
 * ungrouped chart's parts the redraw could not prove its own stay on the slide (`leftKept`). Both ended in the green
 * note. They are said now, as an error, with the same words the Update says. The `leftBehind` estimate still is not
 * (see `same-scale-explode-debris-message.test.ts`).
 */
const host = { selected: null as unknown, explodeNext: undefined as unknown };
const target = { slideId: "s1", shapeId: "a1", left: 10, top: 10 };

vi.mock("../src/render/powerpoint", async (importOriginal) => {
  const real = await importOriginal<typeof import("../src/render/powerpoint")>();
  return {
    ...real,
    updateChartInSlide: async () => host.explodeNext,
    canInsertSlidesFromBase64: () => false,
    loadChartFromSelection: async () => host.selected,
    // The selected chart is a picture (these tests are about what Explode says after its redraw). The slide here has no
    // such shape, so the real read would be unanswered, and Explode refuses a chart it cannot tell.
    anchorIsPicture: async () => true,
  };
});

afterAll(async () => {
  await sleep(250);
});
beforeEach(() => {
  host.explodeNext = undefined;
  host.selected = {
    configJson: JSON.stringify({
      kind: "stacked",
      title: "P",
      width: 400,
      height: 260,
      render: "image",
      data: { categories: ["A", "B", "C"], series: [{ name: "S", values: [1, 2, 3] }] },
    } satisfies ChartConfig),
    target,
  };
});

const noteText = () => $("host-note").textContent ?? "";
async function explode(next: unknown): Promise<string> {
  host.explodeNext = next;
  installHost([makeSlide("s1")]);
  await bootPane();
  $("explode").click();
  for (let i = 0; i < 600 && !/Exploded/.test(noteText()); i++) await sleep(10);
  await sleep(50);
  return noteText();
}

describe("Explode", () => {
  it("says how many of the new chart's shapes sit outside its group", async () => {
    const said = await explode({ ...target, looseShapes: 2 });
    expect(said).toMatch(/Exploded to native shapes/);
    expect(said).toMatch(/2 shapes could not be grouped and sit loose on the slide/);
  });

  it("says the old chart's shapes the redraw kept, in the singular for one", async () => {
    const said = await explode({ ...target, leftKept: 1 });
    expect(said).toMatch(/1 other old shape could not be identified and was left on the slide/);
  });

  it("keeps what was left in the note when Auto-update changes what edits do", async () => {
    await explode({ ...target, leftKept: 1 });
    const auto = $("auto-update") as HTMLInputElement;
    const before = noteText();
    auto.checked = !auto.checked;
    auto.dispatchEvent(new Event("change", { bubbles: true }));
    expect(noteText()).not.toBe(before);
    expect(noteText()).toMatch(/^Exploded to native shapes.*1 other old shape could not be identified/);
  });

  it("stays plain when nothing was left", async () => {
    const said = await explode({ ...target });
    expect(said).toMatch(/Exploded to native shapes/);
    expect(said).not.toMatch(/loose|identified/);
  });

  it("a sentence added while nothing settled is showing is the note, on an open strip", async () => {
    installHost([makeSlide("s1")]);
    await bootPane();
    const { note, appendToNote, noteIsBusy } = await import("../src/taskpane/status");
    for (const before of ["", "busy"] as const) {
      note(before && "Working…", before || "none");
      appendToNote("A blank slide was left.", "err");
      expect(noteText()).toBe("A blank slide was left.");
      expect($("status-strip").hasAttribute("hidden")).toBe(false);
      expect(noteIsBusy()).toBe(false);
    }
  });
});
