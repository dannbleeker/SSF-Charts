// @vitest-environment jsdom
import { describe, expect, it } from "vitest";
import { faults, installHost, makeSlide } from "./helpers/office-host";
import { $, bootPane, sleep } from "./helpers/pane-boot";

/**
 * Elements > Process flow > Insert with the steps box empty (or only commas/blanks).
 * `flowScene()` builds a scene with zero nodes, `insertSceneIntoSlide` draws nothing, and `guard`
 * closes an action that posted no verdict with "Done." in green. `wireAgendaInsert` already
 * refuses this same shape of press ("Nothing inserted — the agenda chapters box is empty").
 */
describe("Process flow Insert with no steps", () => {
  it("does not report Done. over an insert that drew nothing", async () => {
    faults.groupHidesChildren = true;
    const slide = makeSlide("s1");
    const ctx: any = installHost([slide], []);
    ctx.presentation.setSelectedSlides(["s1"]);
    await bootPane();
    ($("flow-steps") as HTMLInputElement).value = " , ,";
    $("flow-steps").dispatchEvent(new Event("input"));
    $("flow-insert").click();
    await sleep(2500);
    const drew = slide.created.filter((s: any) => !s.deleted).length;
    const note = document.getElementById("host-note")!;
    expect(drew).toBe(0);
    expect(note.textContent).toMatch(/^Nothing inserted/);
    expect(note.className).toContain("err");
    expect(note.className, `said "${note.textContent}" over ${drew} shapes`).not.toContain("status-ok");
    faults.groupHidesChildren = false;
  }, 30000);
});
