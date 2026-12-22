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
    // Hides the last three: the chart's own ids are among them (the listing names fewer of the deleted ids than there are).
    // The Update's own reads are honest (its resolve names every id it deletes); the listing behind its delete is short by three.
    F.readsMissingAfter = 3;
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
  if (failDraw) {
    let pushes = 0;
    const real = (slides[0].created.push as (...a: unknown[]) => number).bind(slides[0].created);
    (slides[0].created as unknown as { push: (...a: unknown[]) => number }).push = (...a) => {
      if (++pushes >= 3) throw new Error("GeneralException: the host refused a queued command");
      return real(...a);
    };
  }
  let back = null as Record<string, unknown> | null;
  let wreck = undefined as Record<string, unknown> | undefined;
  try {
    back = (await R.updateChartInSlide(buildChart(next), found.target, {
      tagData: JSON.stringify(next),
    })) as never;
  } catch (e) {
    wreck = R.wreckageOf(e) as never;
  }
  return { R, back, wreck };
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
      /at least \d+ shape\(s\) of the old chart could not be removed, and PowerPoint did not confirm the rest were/,
    );
    expect(said).not.toMatch(/the rest (was|were) removed\b(?!,)/);
  }, 60000);
});

describe("the redraw that failed after its delete (failure path)", () => {
  for (const state of ["named+whole", "named+unproven", "none+whole", "none+unproven"] as State[])
    it(
      state,
      async () => {
        const { wreck } = await ungroupedUpdate(state, true);
        expect(wreck, "precondition: the draw failed after the delete").toBeTruthy();
        const FD = await import("../src/taskpane/failed-draw");
        const lead = FD.chartGoneSentence(wreck as never, false);
        switch (state) {
          case "named+whole":
            expect(wreck?.oldNotRemoved).toBeGreaterThan(0);
            expect(wreck?.oldUnconfirmed).toBeUndefined();
            expect(lead).toMatch(/still on the slide/);
            break;
          case "named+unproven":
            expect(wreck?.oldNotRemoved).toBeGreaterThan(0);
            expect(wreck?.oldUnconfirmed).toBe(true);
            expect(lead).toMatch(
              /At least \d+ shape\(s\) of the old chart are still on the slide, and PowerPoint did not confirm the rest/,
            );
            expect(lead).not.toMatch(/removed only part|restores the part that was removed/);
            expect(lead).toMatch(/If any of it was removed, Undo/);
            break;
          case "none+whole":
            expect(wreck?.oldNotRemoved).toBeUndefined();
            expect(wreck?.oldUnconfirmed).toBeUndefined();
            expect(lead).toMatch(/The chart was removed and not redrawn\. Undo/);
            break;
          case "none+unproven":
            expect(wreck?.oldNotRemoved).toBeUndefined();
            expect(wreck?.oldUnconfirmed).toBe(true);
            expect(lead).toMatch(/did not confirm the old chart was removed/);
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
      /1 chart\(s\) were not redrawn: at least 2 shape\(s\) of their old charts are still on the slide/,
    );
    expect(said.join("\n")).toMatch(
      /1 chart\(s\) were not redrawn and PowerPoint removed only part of each old chart: 3 of its shapes/,
    );
    expect(said.join("\n")).toMatch(
      /1 chart\(s\) were not redrawn, and PowerPoint did not confirm each old chart was removed/,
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
