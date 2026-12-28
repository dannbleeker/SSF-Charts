// @vitest-environment jsdom
import { afterEach, describe, expect, it } from "vitest";
import { faults, installHost, makeSlide, userClicksShape } from "./helpers/office-host";
import { $, bootPane, sleep } from "./helpers/pane-boot";

afterEach(() => {
  faults.textBoxDeletesSelection = false;
});

/** office-js#2775: PowerPoint on the web may delete a shape that is still selected when a text box is added. */
describe("an element insert over a selected shape", () => {
  it("lets go of it first", async () => {
    const slides = [makeSlide("s1"), makeSlide("s2")];
    const box = slides[0].shapes.addGeometricShape("rectangle", { left: 400, top: 300, width: 50, height: 50 });
    const mine = slides[0].created[0];
    expect(box).toBeTruthy();
    const ctx: any = installHost(slides, [mine]);
    ctx.presentation.setSelectedSlides(["s1"]);
    // Looking at a slide lets go of the shape that was selected, as the host does.
    const look = ctx.presentation.setSelectedSlides.bind(ctx.presentation);
    ctx.presentation.setSelectedSlides = (ids: string[]) => {
      userClicksShape(null);
      return look(ids);
    };
    await bootPane();
    faults.textBoxDeletesSelection = true;
    $("kpi-insert").click();
    await sleep(2500);
    expect(slides[0].created.length, "the KPI tile was not drawn").toBeGreaterThan(1);
    expect(slides[0].created.includes(mine), "the shape that was selected is gone").toBe(true);
  }, 30000);
});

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
