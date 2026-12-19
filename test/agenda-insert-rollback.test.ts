// @vitest-environment jsdom
import { afterEach, describe, expect, it } from "vitest";
import { failSyncsOn, installHost, makeSlide, trips } from "./helpers/office-host";
import { $, bootPane, sleep } from "./helpers/pane-boot";

/**
 * Agenda > Insert refused by the host part-way. A chart insert takes back what it drew and says
 * when it could not; the agenda insert left the slides it had added and said only "Failed: …",
 * so a retry doubled them.
 */
afterEach(() => failSyncsOn.clear());

async function agendaRefusedAt(k: number, extra: number) {
  const slides = [makeSlide("s1")];
  const ctx: any = installHost(slides, []);
  ctx.presentation.setSelectedSlides(["s1"]);
  await bootPane();
  ($("agenda-chapters") as HTMLTextAreaElement).value = "One\nTwo\nThree";
  $("agenda-chapters").dispatchEvent(new Event("input"));
  const from = trips.syncs + k;
  for (let i = 0; i <= extra; i++) failSyncsOn.add(from + i);
  $("agenda-insert").click();
  await sleep(30);
  for (let i = 0; i < 400 && $<HTMLButtonElement>("agenda-insert").disabled; i++) await sleep(20);
  await sleep(100);
  failSyncsOn.clear();
  const note = $("host-note");
  return { slides, failed: /status-err/.test(note.className), text: note.textContent ?? "" };
}

describe("an agenda insert the host refuses part-way", () => {
  it("takes back the slides it had added", async () => {
    let seen = 0;
    for (let k = 1; k <= 12; k++) {
      const r = await agendaRefusedAt(k, 0);
      if (!r.failed) continue;
      seen++;
      expect(r.slides.length, `refused at ${k}: ${r.slides.length - 1} agenda slide(s) left on the deck`).toBe(1);
      expect(r.slides[0].id).toBe("s1");
    }
    expect(seen, "no refusal landed in the insert").toBeGreaterThan(0);
  }, 120000);

  it("says how many slides stay when the take-back is refused too", async () => {
    let said = 0;
    for (let k = 1; k <= 12; k++) {
      const r = await agendaRefusedAt(k, 40);
      if (!r.failed || r.slides.length === 1) continue;
      expect(r.text, `refused at ${k}, ${r.slides.length - 1} slide(s) remain`).toMatch(/already (have been )?added/);
      said++;
    }
    expect(said, "no stall left slides behind").toBeGreaterThan(0);
  }, 240000);
});
