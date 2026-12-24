import { describe, it, expect } from "vitest";
import { readFileSync } from "node:fs";
import { sourceDeclaring } from "./helpers/module-source";
import { estimateOfficeShapes } from "../src/core/scene";
import { buildChart } from "../src/core/chart";
import { isSlowInsert, worthOwnSlide, estimateInsertMs, offerSentence, SLOW_INSERT_MS } from "../src/core/insert-cost";
import { sampleConfig } from "../src/core/samples";

/**
 * The slow-insert offer: when the pane speaks up, and what it must never do.
 *
 * Adding a chart to a slide that already holds content costs several times what
 * the same chart costs on an empty one — the host draws shape by shape, and the
 * cost per shape climbs with what is already there. The pane said nothing about
 * it, so a loaded slide simply looked hung.
 *
 * (The archive's famous 32x is a DIFFERENT comparison — a generated deck file
 * against a live insert — and a single insert cannot take the deck path. Mixing
 * the two is what made the first draft promise "nearly instant".)
 *
 * The decision points are covered here as pure functions. The DOM half —
 * `offerOwnSlide` resolving on a click — is wired in `insert-new-chart.ts` and exercised by
 * the pane suites; what matters most is that the RULE is right, because a
 * warning that fires on the everyday case is worse than none.
 *
 * EQUIVALENT MUTANT, recorded rather than chased: widening `worthOwnSlide`'s
 * halving ratio anywhere from 1.0 to about 3.6 changes no answer these tests can
 * see. The archive's buckets are 3886 / 5490 / 13995 / 18074ms, so the ratio
 * between an empty slide and a loaded one lands at 1.4 or 3.6 and never between.
 * A test pinning 2.0 exactly would be testing the constant, not the behaviour.
 */
const shapesOf = (kind: Parameters<typeof sampleConfig>[0]) => estimateOfficeShapes(buildChart(sampleConfig(kind)));

describe("when the pane offers a slide of its own", () => {
  it("never offers a new slide when the CURRENT one is empty", () => {
    // THE BUG THIS TEST FOUND. A big chart takes ~15s on a completely empty
    // slide too — a normal insert draws shape by shape wherever it lands — so
    // "is it slow" alone fires here and offers a new slide that would be exactly
    // as slow. An offer that cannot deliver spends the user's attention and
    // their trust in the next warning.
    for (const kind of ["stacked", "pie", "waterfall"] as const) {
      expect(worthOwnSlide(shapesOf(kind), 0), `${kind} offered a new slide from an empty one`).toBe(false);
    }
  });

  it("speaks up for the same chart on a loaded slide", () => {
    // 35 shapes present is the archive's 21-50 bucket, ~14s a batch — the case
    // the user currently waits through with no explanation, and the one where
    // moving really does help.
    const shapes = shapesOf("stacked");
    expect(worthOwnSlide(shapes, 35), "stayed quiet about a slow insert").toBe(true);
    expect(estimateInsertMs(shapes, 35)).toBeGreaterThan(SLOW_INSERT_MS);
    // Moving has to at least halve it, or it is not worth asking.
    expect(estimateInsertMs(shapes, 0)).toBeLessThanOrEqual(estimateInsertMs(shapes, 35) / 2);
  });

  it("stays quiet about a small chart, however loaded the slide", () => {
    // The halving ratio alone would fire here: ten shapes onto a 35-shape slide
    // is ~14.0s against ~3.9s on a blank one, a clear win by ratio. But 14s is
    // not a wait worth interrupting for, and the offer costs a slide. BOTH tests
    // have to pass before the pane says anything.
    expect(isSlowInsert(10, 35), "a ten-shape chart counted as slow").toBe(false);
    expect(worthOwnSlide(10, 35), "nagged about a ten-shape chart").toBe(false);
  });

  it("is still slow on an empty slide — it just cannot be helped", () => {
    // Keeping the two ideas apart on purpose: the insert IS slow, and saying so
    // in progress is fine. Offering to move it is what would be dishonest.
    const shapes = shapesOf("stacked");
    expect(isSlowInsert(shapes, 0)).toBe(true);
    expect(worthOwnSlide(shapes, 0)).toBe(false);
  });

  it("never fires when the occupancy is unknown", () => {
    // `getSlideShapeBounds` answers null when the host will not describe the
    // slide. The pane treats that as UNKNOWN, never as empty or as loaded: a
    // warning that fires because a read FAILED is worse than one that never
    // fires. The guard is `plan.occupied && …` in insert-new-chart.ts, asserted here as source
    // because the alternative is mounting the whole pane for one boolean.
    const src = readFileSync("src/taskpane/insert-new-chart.ts", "utf8");
    expect(src, "the null-occupancy guard is gone").toMatch(/if \(plan\.occupied && worthOwnSlide\(/);
  });

  /**
   * THE DURATIONS CAME OUT ON 2026-09-05, on the owner's call — BACKLOG item 20.
   *
   * The sentence used to quote both waits, and that was an improvement on the
   * draft before it, which promised a new slide was "nearly instant". What
   * neither version had was a validated model. The curve those numbers come
   * from had never been scored out of sample, and does not survive it: on the
   * 103 rounds it was not fitted to, the two points this offer's ratio is built
   * from read 7,717 and 7,097 — a ratio of 0.9, where a new slide saves nothing
   * at all. Swept across sizes and occupancies, 18 of 36 cells flip.
   *
   * What survives is the part that is MEASURED rather than modelled: the shape
   * count is read off the slide, and occupancy is real three independent ways.
   * So the advice stays and the arithmetic goes.
   */
  it("names the crowding and quotes no duration", () => {
    const said = offerSentence(35);
    expect(said, "the one number here is measured, and it is missing").toContain("holds 35 shapes,");
    expect(said, "a duration came back without a validated refit").not.toMatch(/about .*(second|minute)/i);
    expect(said, "it went back to promising instant").not.toMatch(/instant|immediate/i);
    // Nothing numeric beyond the shape count itself. Blunter than matching
    // phrasings, and it catches a figure smuggled in as "35 shapes, ~40s".
    expect(said.replace("35", ""), "a number crept back into the sentence").not.toMatch(/[0-9]/);
    // The advice has to survive the surgery, or the offer is a question with
    // its reason removed and two buttons.
    expect(said, "no longer says why moving would help").toMatch(/quicker|faster/i);
  });

  it("counts one shape in the singular", () => {
    // A guard for the smallest kind of tell. The pane speaks carefully
    // everywhere else; "1 shapes" in the one message that interrupts the user
    // is the sentence they would remember.
    expect(offerSentence(1)).toContain("holds 1 shape,");
    expect(offerSentence(2)).toContain("holds 2 shapes,");
    expect(offerSentence(0)).toContain("holds 0 shapes,");
  });

  it("feeds the offer the measured count, and nothing modelled", () => {
    // This asserted the OPPOSITE until 2026-09-05 — that the pane handed the
    // offer the real pair from `estimateInsertMs`, one for here and one for a
    // blank slide. That was the right guard while the model was trusted. It is
    // not any more: the curve behind those two numbers had never been scored
    // out of sample and does not survive it. See BACKLOG item 20.
    const src = readFileSync("src/taskpane/insert-new-chart.ts", "utf8");
    expect(src, "the offer is no longer given the slide's real shape count").toMatch(
      /offerOwnSlide\(\s*plan\.occupied\.length,/,
    );
    expect(src, "an estimate went back into the offer's arguments").not.toMatch(
      /offerOwnSlide\([\s\S]{0,160}estimateInsertMs/,
    );
  });

  it("prices what will actually be inserted, not what the scene contains", () => {
    /**
     * THE SENTENCE WAS DESCRIBING AN INSERT THE PANE HAD DECIDED NOT TO PERFORM.
     *
     * `Insert as picture` has shipped as a checkbox for some time, and it makes
     * an insert ONE shape and one sync. But `chartPicture` ran twenty lines
     * BELOW this question, so the offer priced the chart at its native shape
     * count either way: a violin of 253 shapes onto a sixty-shape slide was
     * quoted "about 7 minutes" when what followed was a single `setImage`.
     *
     * The picture is decided first now, and the count reaching the estimate is
     * what the renderer will really draw. `png` is the honest test rather than
     * `cfg.render`, because the renderer's own `wantsPicture` keys off the
     * PAYLOAD — a config asking for a picture whose rasterise failed still
     * inserts shapes, and would otherwise be priced as one.
     *
     * The offer is NOT suppressed for a picture, and that is deliberate: one
     * batch onto a slide holding 36 or more shapes already costs more than
     * SLOW_INSERT_MS on this archive's curve, so "put it on its own slide"
     * remains a real question. Only the number had to stop lying.
     */
    const src = readFileSync("src/taskpane/insert-new-chart.ts", "utf8");
    /**
     * The window grew from 600 to 2600 characters on 2026-09-04, when the
     * too-dense offer (`offerNativeInsteadOfPicture`) was added between these
     * two lines. The INVARIANT is untouched and is the only thing asserted: the
     * picture is decided before any offer prices it. What sits between them is
     * not this test's business — widened rather than deleted, because the
     * ordering it pins is what stopped a violin being quoted "about 7 minutes"
     * for what was a single `setImage`.
     */
    expect(src, "the picture is still decided after the offer").toMatch(
      /const pic = await chartPicture\(planned\.cfg, planned\.scene\);[\s\S]{0,2600}await askAboutForcedPicture\(run\)[\s\S]{0,200}await askAboutOwnSlide\(run\)/,
    );
    expect(src, "the priced count does not come from the payload").toMatch(
      /pricedShapes: pic\.png \? 1 : planned\.sceneShapes/,
    );
    /**
     * And it must not rasterise the same scene twice for ONE insert — the old
     * second call was 700ms spent producing bytes it already had.
     *
     * Scoped to the insert path deliberately. `chartPicture` was called four
     * times in the file this path lived in — the update path, this one, Same Scale, and the JSON
     * batch — so counting them all reads a healthy file as a fault, which is
     * what the first version of this assertion did.
     */
    // The insert path is now a module of its own, and the one `chartPicture` that decides the picture first is taken out
    // of it, as the slice from `pricedShapes` used to leave it out.
    const insertPath = src.replace("const pic = await chartPicture(planned.cfg, planned.scene);", "");
    expect(insertPath.length, "could not find the insert path to scope the count to").toBeGreaterThan(200);
    expect(
      (insertPath.match(/await chartPicture\(/g) ?? []).length,
      "the insert path rasterises more than the one re-render the third button needs",
    ).toBeLessThanOrEqual(1);
    expect(insertPath, "the picture is re-rendered without the config being changed first").toMatch(
      /plan\.cfg\.render = "image";[\s\S]{0,200}await chartPicture\(/,
    );
  });

  it("falls back to the original slide when the add is lost", () => {
    // This host DROPS `slides.add()`. `addSlideForChartOutcome` names no slide when even
    // `addSlides`' retries could not land one, and the insert must then go where
    // the user asked — slowly, but it goes. Losing the offer is a nuisance;
    // losing the chart is not acceptable.
    const src = readFileSync("src/taskpane/insert-new-chart.ts", "utf8");
    expect(src).toMatch(
      /const added = await addSlideForChartOutcome\(\);\s+run\.ownSlideId = added\.slideId \?\? undefined;/,
    );
    expect(src, "a failed add does not tell the user").toMatch(/Could not add a slide/);
    // And the slideId is only passed when one really exists.
    expect(src).toMatch(/ownSlideId \? \{ slideId: ownSlideId \} : \{\}/);
  });

  it("recomputes placement for the empty slide", () => {
    // `at` was cascaded around the shapes on the CROWDED slide. Carrying it to a
    // blank one would offset the chart from obstacles that are not there.
    const src = readFileSync("src/taskpane/insert-new-chart.ts", "utf8");
    expect(src).toMatch(
      /const place = ownSlideId \? \{ left: 60, top: 90 \} : \{ left: plan\.at\.left, top: plan\.at\.top \}/,
    );
  });

  it("adds the slide through the retrying path, not a bare slides.add", () => {
    // `addSlideForChartOutcome` (what `addSlideForChart` calls) must go THROUGH `addSlides`, which retries and books
    // the shortfall into `lastAddsLost`. A hand-rolled add would silently put a
    // chart nowhere and report success.
    const src = sourceDeclaring(/export async function addSlideForChartOutcome\(/, "src/render");
    const fn = src.slice(src.indexOf("export async function addSlideForChartOutcome"));
    const body = fn.slice(0, fn.indexOf("\n}\n"));
    expect(body, "it stopped going through addSlides").toMatch(/await addSlides\(context, 1,/);
    expect(body, "it grew a bare slides.add()").not.toMatch(/slides\.add\(/);
  });
});
