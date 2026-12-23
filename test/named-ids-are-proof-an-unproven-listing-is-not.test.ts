// @vitest-environment jsdom
import { afterEach, describe, expect, it, vi } from "vitest";
import { buildChart } from "../src/core/chart";
import { sampleConfig } from "../src/core/samples";
import { faults, hostSlideSize, installHost, makeShape, makeSlide } from "./helpers/office-host";
import { bootPane } from "./helpers/pane-boot";

/**
 * A listing that cannot show something is GONE can still show it is THERE: an old id it names is positive proof that shape stayed,
 * whether or not the listing is the whole slide. Four states, said apart everywhere a delete is checked:
 *   named + whole      the host kept N: "could not be removed (N)".
 *   named + unproven   the host kept AT LEAST N and nothing is known of the rest: no part is said to have been removed.
 *   none  + whole      gone.
 *   none  + unproven   not confirmed.
 * The fake's `readsMissing` hides the LAST k shapes of a listing (so the ones it still names are real), and `faultShapeGetCount`
 * leaves the count unanswered (so no listing can be proven whole).
 */
const F = faults as Record<string, unknown>;
afterEach(() => {
  vi.resetModules();
});

type State = "named+whole" | "named+unproven" | "none+whole" | "none+unproven";
const ARM: Record<State, () => void> = {
  "named+whole": () => (F.refuseShapeDelete = true),
  "named+unproven": () => {
    F.refuseShapeDelete = true;
    // Hides the FIRST three: the old chart's own ids are among them (the listing names fewer of the deleted ids than there are; a
    // redraw draws the new chart after the old one, so the last shapes of the slide are the new chart's, which prove nothing of the old).
    // The Update's own reads are honest (its resolve names every id it deletes); the listing behind its delete is short by three.
    F.readsMissingAfter = 3;
    F.readsMissingFromStart = true;
  },
  "none+whole": () => {},
  "none+unproven": () => (F.faultShapeGetCount = true),
};

/** An UNGROUPED chart (so its delete names the anchor and every part) alone on its slide. */
async function ungroupedUpdate(state: State, failDraw = false) {
  const slides = [makeSlide("s1")];
  installHost(slides, [], slides[0]);
  F.groupHidesChildren = true;
  hostSlideSize.cx = 12192000;
  hostSlideSize.cy = 6858000;
  await bootPane();
  const R = await import("../src/render/powerpoint");
  R._resetSlideSizeCache();
  const cfg = JSON.parse(JSON.stringify(sampleConfig("combo")));
  cfg.title = "A";
  F.refuseGroups = 100000;
  await R.insertSceneIntoSlide(buildChart(cfg), { tagData: JSON.stringify(cfg), slideId: "s1", left: 30, top: 30 });
  F.refuseGroups = 0;
  const found = (await R.listChartsInDeck()).charts[0];
  const next = JSON.parse(found.configJson);
  next.title = "A2";
  next.width = 400;
  ARM[state]();
  // On the failure path the shapes whose removal is asked are the failed draw's, the LAST ones on the slide: hide the last, not the first.
  if (failDraw) F.readsMissingFromStart = false;
  if (failDraw) {
    let pushes = 0;
    const real = (slides[0].created.push as (...a: unknown[]) => number).bind(slides[0].created);
    (slides[0].created as unknown as { push: (...a: unknown[]) => number }).push = (...a) => {
      // The first batch of the new chart lands (its ids are known and the sweep names them); the second is refused.
      if (++pushes >= 13) throw new Error("GeneralException: the host refused a queued command");
      return real(...a);
    };
  }
  let back = null as Record<string, unknown> | null;
  let wreck = undefined as Record<string, unknown> | undefined;
  let failure: unknown;
  try {
    back = (await R.updateChartInSlide(buildChart(next), found.target, {
      tagData: JSON.stringify(next),
      // Ten a sync, as it was before a draw started small and grew: the failure below is armed at the push after the first ten shapes,
      // and what is asserted is what the listing can prove about them, not how big a first batch is (`a-draw-starts-small-and-grows`).
      shapesPerSync: 10,
    })) as never;
  } catch (e) {
    wreck = R.wreckageOf(e) as never;
    failure = e;
  }
  return { R, back, wreck, failure };
}

describe("the Update that redrew (success path)", () => {
  for (const state of ["named+whole", "named+unproven", "none+whole", "none+unproven"] as State[])
    it(
      state,
      async () => {
        const { back } = await ungroupedUpdate(state);
        const n = back?.oldNotRemoved as number | undefined;
        switch (state) {
          case "named+whole":
            expect(n).toBeGreaterThan(1);
            expect(back?.oldUnconfirmed).toBeUndefined();
            break;
          case "named+unproven":
            expect(n, "what the listing names is counted").toBeGreaterThan(0);
            expect(back?.oldUnconfirmed, "of the rest nothing is known").toBe(true);
            break;
          case "none+whole":
            expect(n).toBeUndefined();
            expect(back?.oldUnconfirmed).toBeUndefined();
            break;
          case "none+unproven":
            expect(n).toBeUndefined();
            expect(back?.oldUnconfirmed).toBe(true);
        }
      },
      60000,
    );

  it("named+unproven counts fewer than named+whole: a minimum, never more than the whole listing's count", async () => {
    const whole = (await ungroupedUpdate("named+whole")).back?.oldNotRemoved as number;
    vi.resetModules();
    const part = (await ungroupedUpdate("named+unproven")).back?.oldNotRemoved as number;
    expect(part).toBeGreaterThan(0);
    expect(part).toBeLessThan(whole);
  }, 120000);

  it("the pane says 'at least', and promises no Undo for a part known to be removed", async () => {
    const { back, R } = await ungroupedUpdate("named+unproven");
    void R;
    const FD = await import("../src/taskpane/failed-draw");
    const said = FD.shapesLeftSentences(back as never).join(" ");
    expect(said).toMatch(
      /at least \d+ shapes of the old chart could not be removed, and PowerPoint did not confirm the rest were/,
    );
    expect(said).not.toMatch(/the rest (was|were) removed\b(?!,)/);
  }, 60000);
});

describe("the redraw that failed after part of the new chart was drawn (failure path)", () => {
  // A redraw draws FIRST and deletes the old chart last, so a failed one never deletes the old chart: what a delete is asked to remove,
  // and what the listing behind it can prove, is the failed draw's own shapes. The old chart is whole in all four states.
  for (const state of ["named+whole", "named+unproven", "none+whole", "none+unproven"] as State[])
    it(
      state,
      async () => {
        const { wreck, failure, R } = await ungroupedUpdate(state, true);
        expect(wreck, "no wreckage: the old chart was never deleted").toBeUndefined();
        const left = R.untouchedOf(failure);
        expect(left, "precondition: the draw failed before the delete").toBeTruthy();
        const FD = await import("../src/taskpane/failed-draw");
        const said = FD.untouchedSentences(failure).join(" ");
        expect(said).toMatch(/^Nothing was changed: the chart on the slide is as it was\./);
        expect(said).not.toMatch(/Undo/);
        switch (state) {
          case "named+whole":
            expect(left?.stayed, "the host kept the shapes it names").toBe(10);
            expect(said).toMatch(
              /The partly drawn chart remains on the slide \(10 of its shapes could not be removed\)\./,
            );
            break;
          case "named+unproven":
            expect(left?.stayed, "what the listing names stayed").toBeGreaterThan(0);
            expect(left?.mayRemain, "of the rest nothing is known").toBeGreaterThan(2);
            expect(said).toMatch(/could not be removed\)/);
            break;
          case "none+whole":
            expect(left?.stayed, "all gone").toBeUndefined();
            expect(left?.mayRemain, "only the shapes that never landed").toBe(2);
            break;
          case "none+unproven":
            expect(left?.stayed).toBeUndefined();
            expect(left?.mayRemain, "nothing proves the draw's shapes went").toBeGreaterThan(2);
        }
      },
      60000,
    );

  it("a deck-wide run says 'at least' for such a chart and still counts the others apart", async () => {
    const FD = await import("../src/taskpane/failed-draw");
    const w = (more: object) => ({ slideId: "s1", strayIds: [], ...more }) as never;
    const said = FD.failedChartsSentences([
      w({ oldNotRemoved: 2, oldUnconfirmed: true }),
      w({ oldNotRemoved: 3 }),
      w({ oldUnconfirmed: true }),
    ]);
    expect(said.join("\n")).toMatch(
      /1 chart was not redrawn: at least 2 shapes of its old chart are still on the slide/,
    );
    expect(said.join("\n")).toMatch(
      /1 chart was not redrawn and PowerPoint removed only part of its old chart: 3 of its shapes/,
    );
    expect(said.join("\n")).toMatch(
      /1 chart was not redrawn, and PowerPoint did not confirm its old chart was removed/,
    );
    expect(said.join("\n")).not.toMatch(/are now empty/);
  }, 60000);
});

describe("the sweep of wreckage (deleteShapesById)", () => {
  async function sweep(state: State) {
    const slides = [makeSlide("s1")];
    installHost(slides, [], slides[0]);
    await bootPane();
    const R = await import("../src/render/powerpoint");
    const shapes = [1, 2, 3].map((k) => {
      const s = makeShape("geometric", "rectangle", { left: k * 9, top: 1, width: 5, height: 5 });
      slides[0].created.push(s);
      return s;
    });
    // None of the four states can lean on the counts: only a listing speaks.
    ARM[state]();
    F.readsMissingAfter = state === "named+unproven" ? 1 : null;
    F.readsMissingBy = 1;
    F.faultShapeGetCount = state === "named+unproven" || state === "none+unproven";
    const report = { unconfirmed: 0 };
    const swept = await R.deleteShapesById(
      "s1",
      shapes.map((s) => s.id),
      report,
    );
    return { swept, report };
  }
  it("named+whole: counted stayed, nothing unconfirmed", async () => {
    const r = await sweep("named+whole");
    expect(r).toEqual({ swept: 0, report: { unconfirmed: 0 } });
  }, 60000);
  it("named+unproven: the ones it names stayed (not swept), the rest is unconfirmed", async () => {
    const r = await sweep("named+unproven");
    expect(r.swept).toBe(0);
    expect(r.report.unconfirmed).toBe(1);
  }, 60000);
  it("none+whole: all gone", async () => {
    const r = await sweep("none+whole");
    expect(r).toEqual({ swept: 3, report: { unconfirmed: 0 } });
  }, 60000);
  it("none+unproven: not counted gone, all unconfirmed", async () => {
    const r = await sweep("none+unproven");
    expect(r.swept).toBe(0);
    expect(r.report.unconfirmed).toBe(3);
  }, 60000);
});

describe("pictureLeft", () => {
  it("a shape the listing names beyond the baseline is counted even when the listing is not whole", async () => {
    const { pictureLeftover, noteListingWhole: _unused } = {
      ...(await import("../src/render/draw-debris")),
      noteListingWhole: 0,
    };
    const shapeOf = (id: string) => ({ id });
    const listing = (ids: string[]) => ({ items: ids.map(shapeOf), isNullObject: false }) as never;
    const sink = {};
    const D = await import("../src/render/draw-debris");
    const baseline = new Set(["a", "b"]);
    const note = (ids: string[], total: number | undefined) => {
      const sk = {};
      D.notePictureCleanup(sk, {
        attempted: true,
        listing: listing(ids),
        count: total === undefined ? undefined : ({ value: total } as never),
      });
      return sk;
    };
    void sink;
    // named + whole, named + unproven (count never answered), none + whole, none + unproven
    expect(pictureLeftover(note(["a", "b", "r"], 3), baseline)).toBe(1);
    expect(pictureLeftover(note(["a", "b", "r"], undefined), baseline)).toBe(1);
    expect(pictureLeftover(note(["a", "b"], 2), baseline)).toBe(0);
    expect(pictureLeftover(note(["a", "b"], undefined), baseline)).toBe("unknown");
    expect(pictureLeftover(note(["a", "b"], 5), baseline)).toBe("unknown");
  }, 60000);
});
