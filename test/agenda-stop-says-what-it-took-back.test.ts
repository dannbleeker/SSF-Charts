// @vitest-environment jsdom
import { afterEach, describe, expect, it, vi } from "vitest";
import { faults, installHost, makeSlide } from "./helpers/office-host";
import { $, bootPane, sleep } from "./helpers/pane-boot";

/**
 * A STOP PART-WAY THROUGH AN AGENDA INSERT TOOK BACK THE SLIDES IT HAD ADDED AND SAID "anything already drawn was kept".
 *
 * The agenda insert is all or nothing: a failure or a Stop removes every slide the run added. The Stop note said the opposite.
 * It says now that they were removed, or how many may still be in the deck when a removal was not confirmed.
 */
afterEach(() => {
  vi.unstubAllGlobals();
  faults.refuseSlideDelete = false;
});

async function agendaStoppedOnSlide3(refuseDelete: boolean) {
  const slides = [makeSlide("s1")];
  const ctx: any = installHost(slides, []);
  ctx.presentation.setSelectedSlides(["s1"]);
  await bootPane();
  const R = await import("../src/render/powerpoint");
  ($("agenda-chapters") as HTMLTextAreaElement).value = "One\nTwo\nThree\nFour";
  $("agenda-chapters").dispatchEvent(new Event("input"));
  const realPush = slides.push.bind(slides);
  (slides as any).push = (...a: any[]) => {
    for (const sl of a) {
      if (sl.id !== "slide-3") continue;
      const cp = sl.created.push.bind(sl.created);
      // The third slide's first shape is the moment the Stop arrives.
      sl.created.push = (...b: any[]) => {
        const r = cp(...b);
        if (sl.created.length === 3) {
          R.requestStop();
          if (refuseDelete) faults.refuseSlideDelete = true;
        }
        return r;
      };
    }
    return realPush(...a);
  };
  $("agenda-insert").click();
  for (let i = 0; i < 100 && !/Stopped/.test($("host-note").textContent ?? ""); i++) await sleep(20);
  await sleep(50);
  return { slides, note: $("host-note").textContent ?? "" };
}

describe("the Stop note of an agenda insert", () => {
  it("says the slides it had added were removed, and they are", async () => {
    const { slides, note } = await agendaStoppedOnSlide3(false);
    expect(slides.length, "the agenda slides stayed").toBe(1);
    expect(note).toMatch(/agenda slides it had added were removed/);
    expect(note).not.toMatch(/kept/);
  });

  it("says how many may still be in the deck when a removal is not confirmed", async () => {
    const { slides, note } = await agendaStoppedOnSlide3(true);
    expect(slides.length - 1, "the host ignored every delete").toBeGreaterThan(0);
    expect(note).toMatch(/agenda slides it had added could not be removed and may still be in the deck/);
    expect(note).not.toMatch(/kept/);
  });
});
