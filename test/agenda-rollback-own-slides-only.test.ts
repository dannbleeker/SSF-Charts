// @vitest-environment jsdom
import { afterEach, describe, expect, it } from "vitest";
import { failSyncsOn, installHost, makeSlide, trips } from "./helpers/office-host";
import { insertAgendaSlides } from "../src/render/powerpoint";
import { buildAgendaScene } from "../src/core/agenda";

/**
 * A refused agenda insert takes back only the slides THIS run's adds created. It used to diff the
 * deck against the listing from before the run and delete every new id in the tail, so a slide the
 * user added while the insert ran (the last slide, say) went with the agenda slides.
 */
afterEach(() => {
  failSyncsOn.clear();
  delete (failSyncsOn as { has?: unknown }).has;
});

async function refusedAt(k: number, where: "tail" | "mid") {
  const slides = [makeSlide("s1"), makeSlide("s2")];
  installHost(slides, []);
  const chapters = ["One", "Two", "Three"];
  const scenes = chapters.map((_, i) => buildAgendaScene(chapters, { highlight: i }));
  const target = trips.syncs + k;
  let injected = false;
  (failSyncsOn as { has: (n: number) => boolean }).has = (n: number) => {
    if (n !== target) return false;
    if (!injected) {
      injected = true;
      const user = makeSlide("userSlide");
      if (where === "tail") slides.push(user);
      else slides.splice(1, 0, user);
    }
    return true;
  };
  let message: string | undefined;
  try {
    await insertAgendaSlides(scenes);
  } catch (e) {
    message = (e as Error).message;
  }
  return { ids: slides.map((s) => s.id), message, injected };
}

describe("agenda rollback deletes only this run's own slides", () => {
  it("never deletes a slide the user appended while the insert ran", async () => {
    let seen = 0;
    let tookBack = 0;
    for (let k = 3; k <= 14; k++) {
      const r = await refusedAt(k, "tail");
      if (r.message === undefined || !r.injected) continue;
      seen++;
      expect(r.ids, `k=${k}`).toContain("userSlide");
      const extra = r.ids.filter((id) => !["s1", "s2", "userSlide"].includes(id));
      // Whatever of the run's own stays is said in the error the pane prints.
      if (extra.length) expect(r.message, `k=${k} left ${extra}`).toMatch(/already added/);
      else tookBack++;
    }
    expect(seen).toBeGreaterThan(0);
    expect(tookBack, "the run's own slides were taken back around the user's").toBeGreaterThan(0);
  }, 120000);

  it("keeps a slide inserted mid-deck, takes back its own, and says what it could not name", async () => {
    let seen = 0;
    let tookBack = 0;
    for (let k = 3; k <= 14; k++) {
      const r = await refusedAt(k, "mid");
      if (r.message === undefined || !r.injected) continue;
      seen++;
      expect(r.ids, `k=${k}`).toContain("userSlide");
      expect(r.ids.slice(0, 3), `k=${k}: the user's and the original slides keep their order`).toEqual([
        "s1",
        "userSlide",
        "s2",
      ]);
      const extra = r.ids.slice(3);
      if (extra.length) expect(r.message, `k=${k} left ${extra}`).toMatch(/already added/);
      else tookBack++;
    }
    expect(seen).toBeGreaterThan(0);
    expect(tookBack, "its own slides came out wherever the user's landed").toBeGreaterThan(0);
  }, 120000);
});
