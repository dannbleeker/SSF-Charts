import { clampDim, DEFAULT_SIZE } from "../core/chart";
import { pushAll } from "../core/agg";
import { clipDeckText } from "../core/deck-text";
import { noMarksReason } from "../core/layout/scatter";
import { drawsNoMarks } from "../core/scene";
import { buildPaneScene } from "./guarded-build";
import { placeChart } from "../core/placement";
import { trace } from "../core/trace";
import type { ChartConfig } from "../core/types";
import type { UpdateLeft } from "../render/render-types";
import {
  addSlideForChartOutcome,
  dropShapeSelection,
  errorText,
  insertSceneIntoSlide,
  isStopped,
  isStopRequested,
  slideSize,
  takeBackAddedSlide,
  takePictureRefused,
  takeUnnamedInsertLeft,
  takeUnnamedUntaggedInsert,
} from "../render/powerpoint";
import { chartPicture } from "./chart-picture";
import { shapeRefusal, withSafeStyle } from "./config-check";
import { insertRestOf, looseAsCounted, ownSlideSentence, sayOnStop, sayOwnSlide, shapesLeftIn } from "./failed-draw";
import { errorLine, t, tn } from "./i18n";
import { note } from "./status";
import { clipChartData } from "./sheet-budget";
import { MAX_CATEGORIES, MAX_SERIES } from "../core/chart";
import { INSERT_ORIGIN, placeOnCurrentSlide, type Placed } from "./slide-placement";

/**
 * Insert batch: one chart per slide for a JSON list, and the sentence that
 * reports how it went.
 */

/** What one Insert batch did, counted — everything its single note reports. */
interface BatchOutcome {
  /** Charts that reached the deck. */
  landed: number;
  /** Of those, the ones that went on the user's own slide because no slide could be added. */
  crowded: number;
  /** Of those, the ones that went there because the slide the add may have made could not be found: an empty slide may be in the deck. */
  unfoundSlide?: number;
  /** Charts that went in cut to what a chart holds (`clipChartData`): their data past the limits is not in the deck. */
  clipped?: number;
  /** Charts that could not be inserted: where they stood in the list, their title, and why. */
  skipped: { n: number; title: string; why: string }[];
  /** Skipped charts whose slide had already been added when they failed. */
  stranded: number;
  rescued: number;
  degraded: number;
  /**
   * Of the landed charts, the ones the renderer drew but could not tag
   * (`lost`): on the slide, and no longer SSF charts. Counted in `landed` too.
   */
  uneditable: number;
  /**
   * Of the landed charts, the ones with no id whose tag the slide would not confirm either way: on the
   * slide, and possibly not SSF charts. Counted in `landed` too.
   */
  unconfirmed?: number;
  /**
   * Of the landed charts, the ones whose list of shapes PowerPoint would not save: editable, but an
   * Update of one leaves its old shapes beside the new chart. Counted in `landed` too.
   */
  unlisted?: number;
  /** `unlisted` where the write of the list never got an answer: it may have landed. Counted in `landed` too. */
  unlistedUnknown?: number;
  /** Of the landed charts, the ones whose group holds only part of their shapes: the rest sit loose beside it. Counted in `landed` too. */
  loose?: number;
  /**
   * Of the `uneditable` charts, the ones that are ALSO loose shapes (no group held them): where they stood in the list, and how many
   * shapes they are on the slides, counted as the user would count them. They are said with what to delete, since inserting them
   * again would leave these where they are.
   */
  uneditableLoose?: { charts: number[]; shapes: number };
  /**
   * What the landed charts left on the slide that the counters above do not say, one record per chart that left something: read whole
   * (`insertRestOf`), so a field of `UpdateLeft` added later (a refused picture's leftover rectangle was the first) is said too.
   */
  left?: Partial<UpdateLeft>[];
  /** The charts that would draw no mark (no data): nothing was put in the deck for them. Not counted in `landed`. */
  empty?: number;
  /** Of the `empty` ones, the scatter and bubble charts without rows named X and Y: said apart, as Insert, Update and Explode say it. Counted in `empty` too. */
  emptyXY?: number;
  /** Stop was pressed. The counts are then not a verdict, and `guard` words the stop. */
  stopped: boolean;
}

/**
 * Insert each chart in `configs` on a slide of its own, fitted to it, and count
 * what became of every one.
 *
 * THE BATCH HAD NO PLACEMENT AT ALL. It handed every chart to the renderer
 * with no left or top, and the renderer's default origin is (60, 90) —
 * so a pasted array of N charts drew N charts on the same point, and one wider
 * than the slide ran 240pt off a 4:3 edge. The single insert had been given the
 * whole rule ("they are built on top of each other", a2078a6) and this handler
 * predates it. Each chart now gets a slide of its own, which is what makes a
 * batch legible, and the single insert's own rule on it: `placeChart` on an
 * empty slide, which keeps the origin and shrinks a chart the slide cannot hold.
 *
 * WHERE NO SLIDE CAN BE ADDED, the chart goes where the user is, placed by
 * `placeOnCurrentSlide` — the single insert's fallback, for the same reason it
 * has one: this host DROPS `slides.add()` calls, and losing the chart is worse
 * than losing the slide. Counted, and said.
 *
 * ONE CHART THAT CANNOT BE INSERTED DOES NOT END THE BATCH. The loop had no
 * per-item isolation, so the first config to throw — one with no `data`,
 * which `normalizeData` refuses on purpose "so a batch isolates a bad chart" — or
 * the first insert the host refused ended it with every earlier chart already on
 * the deck, every later one untried, and "Failed: …" over the lot. The natural
 * retry then inserted the earlier ones a second time. `render-batch.mjs` and the
 * skill's `render-pptx.mjs` isolate each config; so does the demo deck ("fails
 * ALONE and is reported") and Same Scale ("reached {n} of {total}"). This is the
 * one batch that did not.
 *
 * BUILT BEFORE THE SLIDE IS ADDED, so the commonest reason to skip — a config
 * that cannot be built — leaves no blank slide behind. After a host failure the
 * slide is taken back if it is empty, and `stranded` counts the others so the note can say.
 *
 * Only the user's Stop escapes the loop as a throw. It is not a chart that failed.
 */
export async function insertChartBatch(configs: ChartConfig[]): Promise<BatchOutcome> {
  const out: BatchOutcome = {
    landed: 0,
    crowded: 0,
    skipped: [],
    stranded: 0,
    rescued: 0,
    degraded: 0,
    uneditable: 0,
    stopped: false,
  };
  if (!configs.length) return out;
  // Once: it does not change mid-batch, and a host that answers only from its
  // slow rung would otherwise charge that wait per chart.
  const slide = await slideSize();
  // As the single insert does, for the same two published bugs — see `runInsert`.
  await dropShapeSelection();
  for (const [i, c] of configs.entries()) {
    if (isStopRequested()) {
      out.stopped = true;
      // The Stop note follows this one (`guard` appends it): how far the batch got.
      const lead = stopLead(out, configs.length);
      if (lead.length) note(lead.join(" "), "err");
      break;
    }
    // The checks every other way in applies (the JSON box, a link, a template): a list entry that is not a chart, or
    // names a kind the engine does not know, is skipped and says why, instead of reaching the deck's tag.
    const refusal = shapeRefusal(c, c);
    if (refusal) {
      const why = t(refusal.text, refusal.params);
      trace("pane", "a batch chart was refused", { chart: i + 1, why });
      out.skipped.push({ n: i + 1, title: typeof c?.title === "string" ? c.title : "", why });
      continue;
    }
    let slideAdded = false;
    /** The slide added for this chart while nothing is drawn on it; cleared once the chart is in, so a drawn chart's slide is never taken back. */
    let ownSlideId: string | undefined;
    try {
      // Its style is repaired the way a pasted chart's is (see `withSafeStyle`): a hostile one reached every tag.
      const requested = { ...DEFAULT_SIZE, ...withSafeStyle(c, false) };
      // Cut here, as the JSON box, a link and a template cut it (`applyConfig`), and counted for the note once the chart is in.
      const whole = clipChartData(requested.data);
      const wasCut = whole !== requested.data;
      requested.data = whole;
      const size = {
        width: clampDim(requested.width, DEFAULT_SIZE.width),
        height: clampDim(requested.height, DEFAULT_SIZE.height),
      };
      let at: Placed = placeChart([], size, INSERT_ORIGIN, INSERT_ORIGIN, slide);
      let cfg: ChartConfig = { ...requested, width: at.width, height: at.height };
      let scene = buildPaneScene(cfg);
      // A title and axes with no mark are no chart, as shapes or as a picture: said, and nothing is put in the deck for it
      // (neither a slide nor its frame), and no picture is made.
      if (drawsNoMarks(scene)) {
        out.empty = (out.empty ?? 0) + 1;
        if (noMarksReason(cfg) === "needs-xy-rows") out.emptyXY = (out.emptyXY ?? 0) + 1;
        continue;
      }
      let pic = await chartPicture(cfg, scene);
      const added = await addSlideForChartOutcome();
      const slideId = added.slideId ?? undefined;
      slideAdded = !!slideId;
      ownSlideId = slideId;
      if (!slideId) {
        at = (await placeOnCurrentSlide(requested)).at;
        if (at.width !== cfg.width || at.height !== cfg.height) {
          cfg = { ...requested, width: at.width, height: at.height };
          scene = buildPaneScene(cfg);
          pic = await chartPicture(cfg, scene);
        }
      }
      const inserted = await insertSceneIntoSlide(scene, {
        tagData: JSON.stringify(cfg),
        left: at.left,
        top: at.top,
        pictureBase64: pic.png,
        ...(slideId ? { slideId } : {}),
      });
      out.landed++;
      if (wasCut) out.clipped = (out.clipped ?? 0) + 1;
      ownSlideId = undefined;
      // Drawn, and not an SSF chart: the single insert says so in red, and this
      // counted it as landed and said nothing. See `batchClauses`.
      // Read once, whatever the branch: a null insert leaves a verdict that the next chart must not inherit.
      const unnamed = inserted ? "tagged" : takeUnnamedUntaggedInsert();
      const left = inserted ?? takeUnnamedInsertLeft();
      tally(out, i + 1, { inserted, unnamed, left });
      // Apart from the counters above, and not in their else-if chain: a chart can be unlisted AND have left a picture behind.
      const rest = insertRestOf(left);
      if (Object.keys(rest).length) (out.left ??= []).push(rest);
      if (!slideId) {
        if (added.mayHaveAdded) out.unfoundSlide = (out.unfoundSlide ?? 0) + 1;
        else out.crowded++;
      }
      // A warn WITH a png is the rescue succeeding, not failing — see the same
      // distinction in doSameScale.
      // A picture the host refused was drawn as shapes: fallen back, not rescued, whatever the rasterizer's warning says.
      if (takePictureRefused() || (pic.warn && !pic.png)) out.degraded++;
      else if (pic.warn) out.rescued++;
    } catch (err) {
      if (isStopped(err)) {
        // As the single insert does: the slide added for the chart is taken back when it is proved ours and empty (a fresh count
        // of 0), and the Stop says what became of it. A slide holding any shape, a drawn chart included, is left.
        if (ownSlideId) sayOwnSlide(err, ownSlideSentence(await takeBackAddedSlide(ownSlideId)));
        for (const sentence of stopLead(out, configs.length)) sayOnStop(err, sentence);
        throw err;
      }
      const why = errorLine(err);
      trace("pane", "a batch chart was skipped", { chart: i + 1, why: errorText(err), slideAdded });
      out.skipped.push({ n: i + 1, title: typeof c?.title === "string" ? c.title : "", why });
      // Taken back when it is proved ours and empty, as at a Stop above.
      const takenBack = !!ownSlideId && (await takeBackAddedSlide(ownSlideId)) === "removed";
      if (slideAdded && !takenBack) out.stranded++;
    }
  }
  return out;
}

/** What a Stop says of the batch before its own sentence: how many went in, then what those charts left unsaid (skipped, unsaved settings, loose shapes). */
function stopLead(out: BatchOutcome, total: number): string[] {
  if (!out.landed && !out.skipped.length) return [];
  return [stopCountSentence(out.landed, total), batchClauses(out, total).setback].filter(Boolean);
}

/** How far a stopped batch got: "1 of 3 charts went in." */
export function stopCountSentence(landed: number, total: number): string {
  return landed ? t("{n} of {total} charts went in.", { n: landed, total }) : "";
}

/**
 * Count what became of one landed chart. A chart is said once in what its settings did (uneditable, unconfirmed, list not saved);
 * its loose shapes are counted APART from that, because a chart can be both and the second used to be hidden by the first. A chart
 * whose settings were refused AND that no group held is every shape of it loose, the anchor too (`looseAsCounted`).
 */
function tally(
  out: BatchOutcome,
  n: number,
  c: {
    inserted: Awaited<ReturnType<typeof insertSceneIntoSlide>>;
    unnamed: "tagged" | "untagged" | "unknown";
    left: Partial<UpdateLeft>;
  },
): void {
  const { inserted, unnamed } = c;
  const lost =
    inserted?.lost ?? (unnamed === "untagged" ? "no-config" : unnamed === "unknown" ? "unknown-shape" : undefined);
  const loose = looseAsCounted({ ...c.left, ...(lost ? { lost } : {}) });
  if (lost === "no-config") {
    out.uneditable++;
    if (loose.n) {
      const there = out.uneditableLoose ?? { charts: [], shapes: 0 };
      there.charts.push(n);
      // A chart no group held is its `n` shapes; one a group held in part is the group and its `n` others.
      there.shapes += c.left.looseUngrouped ? loose.n : loose.n + 1;
      out.uneditableLoose = there;
    }
    return;
  }
  if (lost === "unknown-shape") out.unconfirmed = (out.unconfirmed ?? 0) + 1;
  else if (inserted?.partsUnlisted) out.unlisted = (out.unlisted ?? 0) + 1;
  else if (inserted?.partsUnlistedUnknown) out.unlistedUnknown = (out.unlistedUnknown ?? 0) + 1;
  if (loose.n) out.loose = (out.loose ?? 0) + 1;
}

/** The clauses about what PowerPoint would not save or group for charts that did go in. */
function wentInButClauses(r: BatchOutcome): string[] {
  const said: string[] = [];
  if (r.unconfirmed)
    said.push(
      tn(
        r.unconfirmed,
        "1 chart went in, but PowerPoint would not confirm its settings were saved — if the pane can't reopen it, Undo (Ctrl+Z) and insert it again.",
        "{n} charts went in, but PowerPoint would not confirm their settings were saved — if the pane can't reopen them, Undo (Ctrl+Z) and insert them again.",
        { n: r.unconfirmed },
      ),
    );
  if (r.unlisted)
    said.push(
      tn(
        r.unlisted,
        "1 chart went in, but PowerPoint would not save the list of its shapes — an Update of it leaves the old shapes beside the new chart.",
        "{n} charts went in, but PowerPoint would not save the list of their shapes — an Update of them leaves the old shapes beside the new charts.",
        { n: r.unlisted },
      ),
    );
  if (r.unlistedUnknown)
    said.push(
      tn(
        r.unlistedUnknown,
        "1 chart went in, but PowerPoint did not confirm the list of its shapes was saved — an Update of it may leave the old shapes beside the new chart.",
        "{n} charts went in, but PowerPoint did not confirm the list of their shapes was saved — an Update of them may leave the old shapes beside the new charts.",
        { n: r.unlistedUnknown },
      ),
    );
  if (r.loose)
    said.push(
      tn(
        r.loose,
        "1 chart went in, but PowerPoint would not group all of its shapes — some sit loose beside the chart.",
        "{n} charts went in, but PowerPoint would not group all of their shapes — some sit loose beside the charts.",
        { n: r.loose },
      ),
    );
  return said;
}

/**
 * What a batch says of the charts that had nothing to draw: those with no values and those scatter or bubble charts with no rows
 * named X and Y. Both at once are one sentence with the count of each, not two "Nothing was drawn" sentences in a row.
 */
function nothingDrawnSentence(noValues: number, emptyXY: number): string {
  if (noValues > 0 && emptyXY)
    return t("Nothing was drawn for {n} charts — {first} and {second}.", {
      n: noValues + emptyXY,
      first: tn(noValues, "1 has no values to draw", "{n} have no values to draw", { n: noValues }),
      second: tn(
        emptyXY,
        "1 is a scatter or bubble chart without rows named X and Y",
        "{n} are scatter or bubble charts without rows named X and Y",
        { n: emptyXY },
      ),
    });
  if (noValues > 0)
    return tn(
      noValues,
      "Nothing was drawn for 1 chart — it has no values to draw.",
      "Nothing was drawn for {n} charts — they have no values to draw.",
      { n: noValues },
    );
  if (emptyXY)
    return tn(
      emptyXY,
      "Nothing was drawn for 1 chart — a scatter or bubble chart needs rows named X and Y.",
      "Nothing was drawn for {n} charts — a scatter or bubble chart needs rows named X and Y.",
      { n: emptyXY },
    );
  return "";
}

/**
 * The two clauses of the batch note that are not about pictures: what was
 * inserted, and what was not.
 *
 * Only the first few skipped charts are named. The note is one line in a narrow
 * pane, and a list of fifty identical host errors is not more informative than
 * three and a count — the trace carries every one.
 *
 * Every count says its own number: "1 chart went in" and "2 charts went in" are two catalogue keys (`tn`), never "chart(s)".
 */
export function batchClauses(r: BatchOutcome, total: number): { base: string; setback: string } {
  const setbacks: string[] = [];
  if (!total) setbacks.push(t("The JSON box holds an empty list."));
  if (r.crowded)
    setbacks.push(
      tn(
        r.crowded,
        "1 chart went on the current slide because PowerPoint would not add a slide for it.",
        "{n} charts went on the current slide because PowerPoint would not add a slide for them.",
        { n: r.crowded },
      ),
    );
  if (r.unfoundSlide)
    setbacks.push(
      tn(
        r.unfoundSlide,
        "1 chart went on the current slide because the slide PowerPoint may have added for it could not be found — an empty slide may have been left in the deck.",
        "{n} charts went on the current slide because the slides PowerPoint may have added for them could not be found — empty slides may have been left in the deck.",
        { n: r.unfoundSlide },
      ),
    );
  if (r.clipped)
    setbacks.push(
      tn(
        r.clipped,
        "1 chart was cut to what a chart holds ({maxSeries} series, {maxCategories} categories) — the rest of its data was left out.",
        "{n} charts were cut to what a chart holds ({maxSeries} series, {maxCategories} categories) — the rest of their data was left out.",
        { n: r.clipped, maxSeries: MAX_SERIES, maxCategories: MAX_CATEGORIES },
      ),
    );
  if (r.skipped.length) {
    // Each reason ends in a full stop of its own, and the sentence adds one (and "; " follows a name, not a stop).
    const named = r.skipped
      .slice(0, 3)
      .map((s) => `chart ${s.n}${s.title ? ` "${clipDeckText(s.title)}"` : ""}: ${s.why.replace(/\.$/, "")}`);
    const more = r.skipped.length - named.length;
    setbacks.push(
      tn(r.skipped.length, "Skipped 1 chart — {which}.", "Skipped {n} charts — {which}.", {
        n: r.skipped.length,
        which: named.join("; ") + (more > 0 ? t("; and {more} more", { more }) : ""),
      }),
    );
  }
  if (r.stranded)
    setbacks.push(
      tn(
        r.stranded,
        "1 slide added for a skipped chart may be empty or half-drawn — delete it if so.",
        "{n} slides added for a skipped chart may be empty or half-drawn — delete them if so.",
        { n: r.stranded },
      ),
    );
  const nothing = nothingDrawnSentence((r.empty ?? 0) - (r.emptyXY ?? 0), r.emptyXY ?? 0);
  if (nothing) setbacks.push(nothing);
  const alsoLoose = r.uneditableLoose;
  // Said apart: "insert them again" is the advice for a chart that is one shape or a group, and for a loose one it leaves the first set.
  const plain = r.uneditable - (alsoLoose?.charts.length ?? 0);
  if (plain)
    setbacks.push(
      tn(
        plain,
        "1 chart went in, but PowerPoint would not save its settings onto it — it is not editable from the pane. Insert it again if you need to keep editing it.",
        "{n} charts went in, but PowerPoint would not save their settings onto them — they are not editable from the pane. Insert them again if you need to keep editing them.",
        { n: plain },
      ),
    );
  if (alsoLoose) {
    const named = alsoLoose.charts.slice(0, 3).join(", ");
    const more = alsoLoose.charts.length - 3;
    const which = named + (more > 0 ? t("; and {more} more", { more }) : "");
    // One loose shape is always one chart: its own sentence, so "1 loose shapes" and "Delete those shapes" are never said.
    setbacks.push(
      alsoLoose.shapes === 1
        ? t(
            "Chart {which} went in as 1 loose shape, and PowerPoint would not save its settings — it is not editable from the pane. Delete that shape before inserting it again.",
            { which },
          )
        : tn(
            alsoLoose.charts.length,
            "Chart {which} went in as {shapes} loose shapes, and PowerPoint would not save its settings — it is not editable from the pane. Delete those shapes before inserting it again, or select them and group them by hand.",
            "Charts {which} went in as {shapes} loose shapes, and PowerPoint would not save their settings — they are not editable from the pane. Delete those shapes before inserting them again, or select them and group them by hand.",
            { which, shapes: alsoLoose.shapes },
          ),
    );
  }
  pushAll(setbacks, wentInButClauses(r));
  if (r.left?.length) setbacks.push(shapesLeftIn(r.left));
  const base = !r.landed
    ? t("Nothing inserted.")
    : r.skipped.length || r.empty || r.crowded || r.unfoundSlide
      ? tn(total, "Inserted {n} of 1 chart.", "Inserted {n} of {total} charts.", { n: r.landed, total })
      : tn(r.landed, "Inserted 1 chart, on its own slide.", "Inserted {n} charts, one per slide.", { n: r.landed });
  return { base, setback: setbacks.join(" ") };
}
