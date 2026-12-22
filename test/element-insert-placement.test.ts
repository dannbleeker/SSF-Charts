// @vitest-environment jsdom
import { describe, expect, it } from "vitest";
import { installHost, makeSlide } from "./helpers/office-host";
import { $, bootPane, sleep } from "./helpers/pane-boot";

/**
 * Elements used to insert at a fixed 120,160, so two inserts stacked exactly. They now go through
 * the placement a chart does (beside, below, or the cascade).
 */
describe("two element inserts on one slide", () => {
  it("do not land on the same point", async () => {
    const slide = makeSlide("s1");
    const ctx: any = installHost([slide], []);
    ctx.presentation.setSelectedSlides(["s1"]);
    await bootPane();
    const origins = new Set<string>();
    for (let press = 0; press < 2; press++) {
      const before = slide.created.length;
      $("harvey-insert").click();
      await sleep(2500);
      const fresh = slide.created.slice(before).filter((s: any) => !s.deleted);
      expect(fresh.length, `press ${press + 1} drew nothing`).toBeGreaterThan(0);
      origins.add(`${Math.min(...fresh.map((s: any) => s.left))},${Math.min(...fresh.map((s: any) => s.top))}`);
    }
    expect([...origins], "both Harvey balls were drawn at one point").toHaveLength(2);
  }, 30000);
});
