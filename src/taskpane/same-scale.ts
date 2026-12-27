import { clampDim, DEFAULT_SIZE, valueExtent } from "../core/chart";
import { estimateNodeCount, paddedGridCells } from "../core/node-estimate";
import { MAX_PART_IDS } from "../render/chart-tags";
import type { ChartConfig } from "../core/types";
import type { Scene } from "../core/scene";
import { buildStoredScene, isBuildable } from "../render/scene-limit";
import {
  isStopped,
  isStopRequested,
  listChartsInDeck,
  listChartsInSelection,
  scanGap,
  scanIsComplete,
  updateChartsInSlides,
  type DeckScan,
  type EditTarget,
  type InsertOptions,
  type UpdatedTargets,
} from "../render/powerpoint";
import { chartPicture } from "./chart-picture";
import { collectRedrawFailures, namesList, unchangedSentences } from "./same-scale-failures";
import { oldMayStay, sayNothingChanged, sayOnStop, sayRemains, shapesLeftIn } from "./failed-draw";
import { adoptKeptSize, dropTarget, followTarget, sameChart } from "./edit-target";
import { rescaleHeld } from "./history";
import { t, tn, type StringKey } from "./i18n";
import { refreshNumberBoxes } from "./number-boxes";
import { state } from "./pane-state";
import { drawPreview } from "./preview";
import { tagName } from "./selection-load";
import { markStopSaid, note } from "./status";
import { inWriteTurn } from "./write-turn";
import { maxOf, minOf, pushAll } from "../core/agg";

/**
 * Same scale: give every chart that can share an axis in the deck (or the selection) one
 * shared axis range, redraw them, and say how many made it.
 */

/**
 * What Same Scale did, then what it cost — one sentence for one slot.
 *
 * THREE NOTES USED TO GO OUT BACK TO BACK: the applied count, then a rescued
 * clause, then a degraded clause, into a channel that holds one. Each
 * replacement re-said "Same scale applied" and dropped the numbers the one
 * before it carried, so a run with both qualifiers showed only the degraded
 * clause — losing the rescued count, the chart count and the shared max.
 *
 * The rescued charts are the ones that cost most to lose. They went in as
 * PICTURES, and "Explode to native shapes" is the way back; saying nothing
 * about them steers the user away from the one control that recovers them.
 * `pane-host-actions.test.ts` already guards that harm from the other
 * direction — "does not report a successful auto-picture rescue as a fallback
 * to shapes" — and this was the same harm by a different route.
 *
 * OUTCOME FIRST, THEN QUALIFIERS, which is why this is not
 * `insertOutcomeSentence`. That one puts setbacks first and its docstring
 * argues for it; the same join under the opposite rule would make one of the
 * two comments a lie.
 *
 * TAKES TRANSLATED TEXT. Each clause is its own catalogue key with its own
 * params, so `t()` runs at the call site and this only joins. Exported for the
 * same reason `elapsedLabel` is: so what it says can be asserted directly.
 *
 * A RESCUE IS NOT A FAILURE — the comment at the call site is emphatic that it
 * is the guard working — so only `degraded` makes this red. So does `setback`,
 * which Insert batch uses for what it skipped or could not give a slide: work the
 * user asked for that did not happen.
 */
export function sameScaleNote(parts: {
  base: string;
  /** What decided the shared maximum when it was not the data, and the charts left on a scale of their own. Never an error. */
  held?: string;
  rescued?: string;
  degraded?: string;
  setback?: string;
  /** A hint, not a failure: charts most likely fine that the host would not confirm. Never makes the note an error. */
  unconfirmed?: string;
}): {
  text: string;
  status: "ok" | "err";
} {
  return {
    text: [parts.base, parts.held, parts.rescued, parts.degraded, parts.setback, parts.unconfirmed]
      .filter(Boolean)
      .join(" "),
    status: parts.degraded || parts.setback ? "err" : "ok",
  };
}

/**
 * The charts Same Scale can put on one scale, read from the tags the scan found,
 * and the sentence about the ones it could not read (empty when there were none).
 *
 * A CHART THAT CANNOT BE READ IS LEFT OUT, NOT A REASON TO STOP.
 *
 * This was one `.map(JSON.parse).map(valueExtent)` over every tagged shape in the
 * deck, so the first tag that threw ended the whole run before anything was
 * touched — "Failed: chart config has no `data` object", over a deck of twenty
 * good charts. The tag does not have to be corrupt to throw: the skill used to
 * write `POWERCHART_CONFIG` onto the agenda slides it builds, `{kind: "agenda",
 * chapters}` with no data, and a deck-wide scan lists the group as a chart. A
 * hand-edited tag (`{not json`, `null`) did the same. `valueExtent` runs
 * `normalizeConfig`, which throws on purpose for a config it cannot draw.
 *
 * A chart with no value axis (a pie) answers null and is passed over without a
 * word, as it always was; one with an axis the run cannot set (`keepsOwnScale`)
 * is counted, and one that THROWS is named in the note.
 */
function readChartsToRescale(charts: { target: EditTarget; configJson: string }[]): {
  parsed: Parsed[];
  skipped: string;
  /** Charts `buildStoredScene` would refuse alone: named in the "could not draw" note, never read or built. */
  undrawable: string[];
  /** How many have a value axis and take no part. */
  ownScale: number;
  tooLarge: boolean;
} {
  const undrawable: string[] = [];
  const unreadable = new Map<string, number>();
  const parsed: Parsed[] = [];
  let total = 0;
  let cells = 0;
  let ownScale = 0;
  let tooLarge = false;
  for (const c of charts) {
    let cfg: ChartConfig | undefined;
    try {
      cfg = JSON.parse(c.configJson) as ChartConfig;
      // A chart that could never be built is left out before anything walks it. It used to stay in `parsed`, so
      // `rescaleCharts` built every scene, this one threw, and every other scene was built a second time: one forged
      // tag doubled the build of a deck at the budget.
      if (!isBuildable(cfg)) {
        undrawable.push(tagName(cfg));
        continue;
      }
      // The PADDED GRID is charged first, to every chart that is looked at and whatever `valueExtent` would answer:
      // `normalizeData` pads every series to the category count, so a 16 KB tag of blank categories is a million
      // cells of work (0.2 s here, 0.9 s in the build) that no node estimate sees, and a chart with no value axis
      // used to cost nothing at all (4,200 of them fit the scan: 14 minutes). The run is refused at the chart whose
      // grid passes `SAME_SCALE_CELL_BUDGET`, before that chart is read.
      cells += paddedGridCells(cfg);
      if (cells > SAME_SCALE_CELL_BUDGET) {
        tooLarge = true;
        break;
      }
      // Sized BEFORE `valueExtent`, which walks every value: a deck of chart tags that together pass the budget is
      // refused at the chart that passes it, not after all of them have been read (31 charts of 2.1 MB of settings
      // were ~16 s of synchronous reading before the refusal). A chart with no value axis never counts toward the
      // nodes, so it is only let decide the matter once it would tip the total.
      const cost = sameScaleCost(cfg);
      if (total + cost > SAME_SCALE_NODE_BUDGET) {
        if (valueExtent(cfg)) {
          tooLarge = true;
          break;
        }
        if (keepsOwnScale(cfg)) ownScale++;
        continue;
      }
      const extent = valueExtent(cfg);
      if (extent) {
        total += cost;
        parsed.push({ target: c.target, cfg, extent });
      } else if (keepsOwnScale(cfg)) ownScale++;
    } catch {
      // The same name twice is counted.
      const name = tagName(cfg);
      unreadable.set(name, (unreadable.get(name) ?? 0) + 1);
    }
  }
  const names = [...unreadable].map(([name, n]) => (n > 1 ? `${name} ×${n}` : name));
  const unreadableCount = [...unreadable.values()].reduce((a, b) => a + b, 0);
  const skipped = unreadable.size
    ? tn(
        unreadableCount,
        "Skipped 1 chart it could not read — {which}.",
        "Skipped {n} charts it could not read — {which}.",
        { n: unreadableCount, which: namesList(names) },
      )
    : "";
  return { parsed, skipped, undrawable, ownScale, tooLarge };
}

/** Has the chart a value axis that Same scale does not set? Its lines or its data range decide it alone. */
const keepsOwnScale = (cfg: ChartConfig): boolean =>
  !!cfg.pareto ||
  ["combo", "radar", "violin", "candlestick"].includes(cfg.kind) ||
  !!(cfg.multiples && cfg.decorations?.sparkline);

function ownScaleSentence(n: number): string {
  return n
    ? tn(
        n,
        "1 chart keeps its own scale: a combo, Pareto, radar, violin or candlestick chart, or a table of sparklines, takes no part in Same scale.",
        "{n} charts keep their own scale: combo, Pareto, radar, violin and candlestick charts, and tables of sparklines, take no part in Same scale.",
        { n },
      )
    : "";
}

/**
 * A chart's stored scale as Same scale leaves it. `autoMin` and `autoMax` are the minimum and maximum Same scale
 * itself wrote, kept beside `min` and `max` in the tag (JSON, so they survive the slide) and ignored by the engine,
 * which reads only `min` and `max`. A bound with no mark beside it is taken to be the user's: decks Same scale
 * rewrote before `autoMax` existed hold maxima that cannot be told from one typed into Axis scale.
 */
export type StoredScale = NonNullable<ChartConfig["scale"]> & { autoMin?: number; autoMax?: number };

type Extent = NonNullable<ReturnType<typeof valueExtent>>;
type Parsed = { target: EditTarget; cfg: ChartConfig; extent: Extent };

/**
 * Pin every chart to the union of their extents and build its scene.
 *
 * One chart whose scene cannot be built (a hostile or damaged config can throw
 * out of `buildChart`: 100,000 nested levels in a title is a RangeError) is left
 * out, named in `skipped`, and the union is taken again over the rest, so the
 * others still share one scale and none carries a bound that came from a chart
 * that was not drawn. Nothing is written here.
 *
 * Apply the shared scale FIRST, then build. Rasterising inside the same map
 * would capture the pre-scale scene — an image chart would be re-inserted
 * showing the old axis while the pane reported success.
 */
export function rescaleCharts(
  all: Parsed[],
  /** Charts already left out as unbuildable, named in the same "could not draw" sentence. */
  undrawable: string[] = [],
): {
  max: number;
  rescaled: { target: EditTarget; cfg: ChartConfig; was: ChartConfig["scale"]; scene: Scene }[];
  skipped: string;
  /** The charts whose own set maximum is above every chart's data and so decided the shared one, by name. */
  heldMax: string[];
} {
  // What the slide held before, which `followRescale` compares the pane's boxes to.
  const was = new Map(all.map((c) => [c, c.cfg.scale]));
  const dropped: string[] = [...undrawable];
  let live = all;
  let heldBy: Parsed[];
  for (;;) {
    // A stacked column's extent is the SUM of its series, so the union carries float noise
    // (0.1 + 0.2 is 0.30000000000000004) that would be stored in every tag and printed in
    // the note and the Axis-scale box. Twelve significant digits is below anything a
    // chart can show and above the noise.
    const tidy = (n: number) => Number(n.toPrecision(12));
    // A minimum the user SET on a chart is part of what that chart says (a truncated axis), and it
    // was written over with "automatic" unless the union went below zero. Each chart's bound is its own
    // minimum where it has one, and the shared minimum is the lowest bound: it is written when it is
    // below zero (as before) or is one a chart set; when a lower automatic bound wins, the shared axis
    // cannot start at the set one, and the minimum stays automatic.
    // A minimum this feature wrote itself (`autoMin` names it, and it still equals `min`) is not one the user
    // set: it came from another chart's negative value and is automatic again once the data no longer needs it.
    const setMin = (c: Parsed): number | undefined => {
      const w = was.get(c) as StoredScale | undefined;
      const m = w?.min;
      if (typeof m !== "number" || !Number.isFinite(m) || m === w?.autoMin) return undefined;
      return tidy(m);
    };
    // A logarithmic axis has no zero: such charts share a foot of their own, the lowest any of them needs or was set to.
    const isLog = (c: Parsed) => c.extent.logMin !== undefined;
    const setFoot = (c: Parsed) => (isLog(c) && setMin(c)! > 0 ? setMin(c) : undefined);
    const logMin = tidy(minOf(live.filter(isLog).map((c) => setFoot(c) ?? c.extent.logMin!)));
    const linear = live.filter((c) => !isLog(c));
    const min = tidy(minOf(linear.map((c) => setMin(c) ?? c.extent.min)));
    const keepMin = min < 0 || linear.some((c) => setMin(c) === min);
    // The same for a MAXIMUM the user set (a score chart pinned at 100): it is part of what that chart says, and the
    // shared one is the largest of every extent and every set maximum. One Same scale wrote itself (`autoMax`, still
    // equal to `max`) follows the data again.
    const setMax = (c: Parsed): number | undefined => {
      const w = was.get(c) as StoredScale | undefined;
      const m = w?.max;
      if (typeof m !== "number" || !Number.isFinite(m) || m === w?.autoMax) return undefined;
      return tidy(m);
    };
    const dataMax = tidy(maxOf(live.map((c) => c.extent.max)));
    const max = tidy(maxOf([dataMax, ...live.map((c) => setMax(c) ?? dataMax)]));
    // Charts whose own set maximum is above every extent: the ones that decided the axis.
    heldBy = max > dataMax ? live.filter((c) => setMax(c) === max) : [];
    const rescaled: { target: EditTarget; cfg: ChartConfig; was: ChartConfig["scale"]; scene: Scene }[] = [];
    const failed: Parsed[] = [];
    for (const c of live) {
      // Written by us (not a minimum some chart set): remembered, so the next run can tell.
      const foot = isLog(c) ? logMin : keepMin ? min : undefined;
      const wrote = foot !== undefined && !live.some((l) => (isLog(c) ? setFoot(l) : setMin(l)) === foot);
      // The maximum is marked on every chart whose own was not the one that was kept: written by us, so it follows the data.
      const wroteMax = setMax(c) !== max;
      c.cfg.scale = {
        min: foot,
        max,
        ...(wrote ? { autoMin: foot } : {}),
        ...(wroteMax ? { autoMax: max } : {}),
      } as StoredScale;
      try {
        rescaled.push({ ...c, was: was.get(c), scene: buildStoredScene(c.cfg) });
      } catch {
        failed.push(c);
      }
    }
    if (!failed.length || live.length - failed.length < 1) {
      for (const c of failed) c.cfg.scale = was.get(c);
      const names = [...dropped, ...failed.map((c) => tagName(c.cfg))];
      return {
        max,
        rescaled,
        skipped: names.length ? skippedBuild(names) : "",
        heldMax: heldBy.filter((c) => !failed.includes(c)).map((c) => tagName(c.cfg)),
      };
    }
    for (const c of failed) c.cfg.scale = was.get(c);
    pushAll(
      dropped,
      failed.map((c) => tagName(c.cfg)),
    );
    live = live.filter((c) => !failed.includes(c));
  }
}

/** Says which chart's own maximum decided the axis (so the data did not), and how to let it follow the data. */
function heldMaxSentence(max: number, names: string[]): string {
  if (!names.length) return "";
  return t(
    "The maximum {max} comes from the Axis scale max set on {which}, so the axis does not follow the data — clear that box to let it.",
    { max, which: namesList(names, 3) },
  );
}

function skippedBuild(names: string[]): string {
  return tn(
    names.length,
    "Skipped 1 chart it could not draw — {which}.",
    "Skipped {n} charts it could not draw — {which}.",
    {
      n: names.length,
      which: namesList(names),
    },
  );
}

/** `selected`: how many charts the selection holds, so two selected with one value axis are not told to select two. */
function sayNeedsTwoCharts(scope: "deck" | "selection", skipped: string, selected = 0): void {
  note(
    [
      scope === "deck"
        ? t("Same scale needs at least two charts in the deck that can share an axis.")
        : selected >= 2
          ? t("Same scale needs at least two charts among the selected that can share an axis.")
          : t("Select two or more charts (Ctrl-click), then apply Same scale."),
      skipped,
    ]
      .filter(Boolean)
      .join(" "),
    "err",
  );
}

/**
 * The most shapes (by core's estimate) one Same Scale run will build scenes for: 16 x `MAX_PART_IDS`, 2,097,152.
 *
 * `rescaleCharts` builds every chart's scene up front and keeps them all until the redraw is done, in one synchronous
 * run that Stop cannot interrupt. Each chart is bounded alone (`buildStoredScene` refuses one past `MAX_PART_IDS`) and
 * the whole read by `DECK_SCAN_CONFIG_BUDGET` (64 MiB of settings), but not their product: 400 legal 1000 x 20 charts
 * (65 KB of settings each, 26 MB in all) took 49.7 s and held 2 GB. Building costs about a microsecond per estimated
 * node (measured 0.5 to 1.1 on bars, lines, areas, heat maps and waterfalls at 500 x 10 to 1000 x 20), so this
 * budget is a build of 0.9 to 1.4 s (measured at the budget: 12 clustered, 10 waterfall or 12 line charts of 1000 x 20, or
 * 350 clustered of 100 x 5; 175,000 to 480,000 nodes) and still lets a few hundred ordinary charts (1,000 to 6,000
 * estimated nodes each) through. The estimate runs 4 to 12 times over what a chart draws.
 *
 * That is the build of charts that are FILLED. `normalizeData` pads every series to the category count, work the node
 * estimate does not price for a sparse grid: `SAME_SCALE_CELL_BUDGET` bounds it.
 */
export const SAME_SCALE_NODE_BUDGET = 16 * MAX_PART_IDS;

/**
 * The most padded grid cells (categories x series, `paddedGridCells`) one Same Scale run may look at: 8 x `MAX_PART_IDS`,
 * 1,048,576, which is exactly one chart at the grid caps (4096 x 256).
 *
 * `normalizeData` pads every series to the category count, so each chart that is read costs its whole grid in
 * `valueExtent` (measured 0.2 s per million cells) and, when it is built, in the build (0.9 s per million), whatever
 * the cells hold. The node budget cannot see that: a chart with no value axis is never added to it, and a sparse
 * clustered chart is priced by its filled cells (39 charts of one value each, 52,832 nodes apiece, fit it and took
 * 34 to 45 s). Every chart looked at is charged here BEFORE it is read, whatever the read answers, so the run is
 * bounded by one budget of grid work (about a second) however many tags the deck holds. An ordinary chart is
 * hundreds to a few thousand cells, and a chart the node budget lets through at 8 nodes a cell is under 262,144.
 */
export const SAME_SCALE_CELL_BUDGET = 8 * MAX_PART_IDS;

/**
 * What one chart adds to the budget: core's estimate of its nodes, or the most one chart may hold when that is not a number.
 *
 * A chart `buildStoredScene` would refuse alone (a forged 4096 x 256 tag) adds nothing: it is skipped as "could not
 * draw" whatever the rest of the deck is, and counting it made one hostile tag refuse a deck of good charts.
 */
function sameScaleCost(cfg: ChartConfig): number {
  if (!isBuildable(cfg)) return 0;
  const n = estimateNodeCount(cfg);
  return Number.isFinite(n) ? n : MAX_PART_IDS;
}

/** True when the charts together are past `SAME_SCALE_NODE_BUDGET`. Nothing is built, and nothing is written. */
export function sameScaleTooLarge(charts: { cfg: ChartConfig }[]): boolean {
  let total = 0;
  for (const c of charts) {
    total += sameScaleCost(c.cfg);
    if (total > SAME_SCALE_NODE_BUDGET) return true;
  }
  return false;
}

/** Say so and stop, before any scene is built, when the run is past the budget. */
function refuseOversizedRun(read: { parsed: { cfg: ChartConfig }[]; tooLarge: boolean }): boolean {
  if (!read.tooLarge && !sameScaleTooLarge(read.parsed)) return false;
  note("Too many chart shapes for one Same scale — select fewer charts and try again. Nothing was changed.", "err");
  return true;
}

/**
 * What to do about a deck scan that was short, by what made it short. A slide or shape that would not answer is the host's and a retry
 * may get through; a chart inside a group needs ungrouping first; a chart past the read budget is left out again on every retry, so the
 * advice is the selection, which reads only what is chosen.
 */
function deckGapAdvice(scan: DeckScan): StringKey {
  if (scan.overBudget)
    return "Same scale needs to see the whole deck first — {gap}. Select the charts that should share a scale and use Same scale (selection) instead; nothing was changed.";
  if (scan.nested.length)
    return "Same scale needs to see the whole deck first — {gap}. Try again once that is done; nothing was changed.";
  return "Same scale needs to see the whole deck first — {gap}. Try again; nothing was changed.";
}

/**
 * The charts this run would rescale, or undefined once it has said why it cannot: a deck scan that could not see the
 * whole deck, or a selection with charts past the read budget. Either is refused whole, never rescaled as the subset
 * that was read. The scale is the union of ALL the charts, so one left out would keep its own axis under a note that
 * says they share one.
 */
async function chartsToRescale(
  scan: DeckScan | null,
): Promise<{ target: EditTarget; configJson: string }[] | undefined> {
  const picked = scan ? undefined : await listChartsInSelection();
  if (scan && !scanIsComplete(scan)) {
    note(deckGapAdvice(scan), "err", { gap: scanGap(scan) });
    return undefined;
  }
  if (picked?.overBudget) {
    note(
      tn(
        picked.overBudget,
        "1 of the selected charts is too large to read with the others — select fewer charts and try again. Nothing was changed.",
        "{n} of the selected charts are too large to read with the others — select fewer charts and try again. Nothing was changed.",
        { n: picked.overBudget },
      ),
      "err",
    );
    return undefined;
  }
  return scan ? scan.charts : picked!.charts;
}

/**
 * think-cell's Set Same Scale: pin every chart that can share an axis (in the deck, or
 * just the selected ones) to the union of their extents and re-render them.
 *
 * It rewrites charts, so it takes a turn like any other write — see
 * `inWriteTurn`. Without one an auto-update pushed straight into the batch.
 */
export const doSameScale = (scope: "deck" | "selection" = "deck") => inWriteTurn(() => runSameScale(scope));

/**
 * The sentence for the charts whose settings the settle could not confirm (`unknown-shape`: the host would not show the
 * slide, or would not give a shape's box, or the new shape's id was never read back). They were rescaled and are
 * most likely fine, so this is not the "no longer editable" sentence; it counts them, which nothing else did, and says
 * how to check one. The pane's own chart, when it was one of them, is already said (`paneLostSentence`) and not counted again.
 */
function unconfirmedSentence(applied: { lost?: string }[], paneOwnSaid: boolean): string {
  const n = applied.filter((x) => x.lost === "unknown-shape").length - (paneOwnSaid ? 1 : 0);
  return n > 0
    ? tn(
        n,
        "1 chart was rescaled, but PowerPoint would not confirm its settings were kept. Click it and press Edit it to check.",
        "{n} charts were rescaled, but PowerPoint would not confirm their settings were kept. Click one and press Edit it to check.",
        { n },
      )
    : "";
}

/**
 * Same scale, ONE CHART AT A TIME: each chart is drawn, proven whole, grouped and tagged, and its old chart removed in a request context
 * of its own, so a failure, a stall or a stale proxy of one chart cannot touch the next, and a Stop is taken between charts. A chart whose
 * redraw fails stays as it was (the new chart is drawn first, see `draw-first.ts`) and the rest go on. Where all of them failed, the note
 * names each that PowerPoint refused; a failure nobody named, or a Stop alone, is thrown for `guard` to word. Answers what one `updateChartsInSlides` call over all of them would: the targets, in order, and one answer per chart asked.
 */
async function updateOneByOne(
  items: { scene: Scene; target: EditTarget; opts?: InsertOptions }[],
  onFailed: (item: { scene: Scene; target: EditTarget; opts?: InsertOptions }, err: unknown) => void,
): Promise<UpdatedTargets> {
  const targets: EditTarget[] = [];
  const perItem: (EditTarget | null)[] = [];
  const unconfirmed: number[] = [];
  const settingsGone: number[] = [];
  let firstFailure: unknown;
  /** A chart the host refused, named by `onFailed`: the note on those charts says what became of each, and of a Stop after them. */
  let refused = false;
  let landed = 0;
  let stopped = false;
  for (const [k, item] of items.entries()) {
    if (stopped || isStopRequested()) {
      // Never reached: as it was.
      stopped = true;
      targets.push(item.target);
      perItem.push(null);
      continue;
    }
    let named = false;
    try {
      const one = await updateChartsInSlides([item], (it, e) => {
        named = true;
        onFailed(it, e);
      });
      pushAll(targets, one);
      perItem.push(one.perItem?.[0] ?? null);
      if (one.unconfirmed?.length) unconfirmed.push(k);
      if (one.settingsGone?.length) settingsGone.push(k);
      landed++;
    } catch (err) {
      firstFailure ??= err;
      perItem.push(null);
      // A Stop is `guard`'s to word, and the chart stays as it was. A chart `onFailed` named is already in "would not redraw": it comes
      // back with its old target, as in a batch, so `missed` does not count it a second time. Any other throw is a chart nobody
      // named: left out of the targets, so the note counts it as missed instead of applied.
      if (isStopped(err)) stopped = true;
      else if (named) refused = true;
      if (isStopped(err) || named) targets.push(item.target);
    }
  }
  if (!landed && firstFailure !== undefined && !refused) throw firstFailure;
  Object.defineProperty(targets, "perItem", { value: perItem });
  Object.defineProperty(targets, "unconfirmed", { value: unconfirmed });
  Object.defineProperty(targets, "settingsGone", { value: settingsGone });
  return targets as UpdatedTargets;
}

type Rescaled = ReturnType<typeof rescaleCharts>["rescaled"];

/** What the run goes on with once the scan, the read and the rescale have agreed there is something to write. */
interface RescalePlan {
  rescaled: Rescaled;
  /** The charts left out as unbuildable, in words: said on whichever note ends the run. */
  skipped: string;
  /** What decided the shared maximum when it was not the data, and the charts that keep a scale of their own. */
  held: string;
  max: number;
}

/**
 * Scan, read, refuse and rescale: everything before the first write. `undefined` when the run ends here, and whatever the
 * person is to be told has already been said.
 */
async function prepareSameScale(scope: "deck" | "selection"): Promise<RescalePlan | undefined> {
  // A deck-wide scan that could not see the whole deck cannot be the basis for
  // "the deck now shares one scale" — that sentence is the entire feature, and
  // it was being printed in green over a scan the code already knew was short.
  // A real host produced `unread=8 slides=8` and, later in the same run,
  // `unread=7 slides=8`; the self-test caught the consequence by re-reading the
  // deck afterwards (`1 of 6 charts carry the shared scale`) and this path,
  // which does not re-read, would have said 6 of 6.
  const scan = scope === "deck" ? await listChartsInDeck() : null;
  const charts = await chartsToRescale(scan);
  if (!charts) return undefined;
  const read = readChartsToRescale(charts);
  if (refuseOversizedRun(read)) return undefined;
  const built = rescaleCharts(read.parsed, read.undrawable);
  const parsed = built.rescaled;
  const skipped = [read.skipped, built.skipped].filter(Boolean).join(" ");
  const ownScale = ownScaleSentence(read.ownScale);
  if (parsed.length < 2) {
    sayNeedsTwoCharts(scope, [ownScale, skipped].filter(Boolean).join(" "), charts.length);
    return undefined;
  }
  const { max, rescaled } = built;
  const held = [heldMaxSentence(max, built.heldMax), ownScale].filter(Boolean).join(" ");
  return { rescaled, skipped, held, max };
}

/** What the redraw batch leaves for the notes. */
interface RedrawOutcome {
  applied: UpdatedTargets;
  pictures: Awaited<ReturnType<typeof chartPicture>>[];
  fails: ReturnType<typeof collectRedrawFailures>;
}

/**
 * Rasterise the image-mode charts and redraw every chart one at a time. A chart whose redraw fails is left as it was (the new chart is
 * drawn beside the old one first), and `fails` says which.
 */
async function redrawAndSweep(rescaled: Rescaled): Promise<RedrawOutcome> {
  // Rasterise every image-mode chart before opening the request context — one
  // context for the whole deck is the property doSameScale exists to protect,
  // and awaiting a canvas inside it would be both slower and unsafe.
  const pictures = await Promise.all(rescaled.map((c) => chartPicture(c.cfg, c.scene)));
  const fails = collectRedrawFailures();
  const applied = await updateOneByOne(
    rescaled.map((c, i) => ({
      scene: c.scene,
      target: c.target,
      opts: { tagData: JSON.stringify(c.cfg), pictureBase64: pictures[i].png },
    })),
    fails.onFailed,
  );
  return { applied, pictures, fails };
}

/** The note for a run in which PowerPoint would not redraw some charts: which, what they left, and what was never reached. */
function sayStalled(fails: RedrawOutcome["fails"], facts: RunFacts, missed: number): void {
  const { stalled } = fails;
  note(
    [
      tn(
        stalled.length,
        "Same scale: PowerPoint would not redraw 1 chart — {which}.",
        "Same scale: PowerPoint would not redraw {n} charts — {which}.",
        { n: stalled.length, which: namesList(stalled) },
      ),
      ...unchangedSentences(fails),
      missed > 0
        ? tn(
            missed,
            "1 more was never reached — the deck is not on one scale.",
            "{missed} more were never reached — the deck is not on one scale.",
            { missed },
          )
        : "",
      ...reachedSentences(facts, "stalled"),
    ]
      .filter(Boolean)
      .join(" "),
    "err",
  );
}

/** The note for a run in which the host would not answer for some charts at all. */
function sayMissed(facts: RunFacts, missed: number): void {
  const { applied, total } = facts;
  note(
    [
      tn(
        missed,
        "Same scale reached {n} of {total} charts — the other one is no longer on the slide, or PowerPoint would not answer for it. The deck is not on one scale; try again.",
        "Same scale reached {n} of {total} charts — the other {missed} are no longer on the slide, or PowerPoint would not answer for them. The deck is not on one scale; try again.",
        { n: applied.length, total, missed },
      ),
      ...reachedSentences(facts, "missed"),
    ]
      .filter(Boolean)
      .join(" "),
    "err",
  );
}

/** The success note, composed once: the applied count, then what qualifies it. */
function saySameScaleApplied(
  plan: RescalePlan,
  { applied, pictures }: RedrawOutcome,
  paneLost: EditTarget["lost"] | undefined,
  leftOver: string,
): void {
  const { held, max, skipped } = plan;
  // `warn` alone is not a failure. `chartPicture` returns a warn WITH a png on
  // its SUCCESS path — the web auto-picture rescue, where a chart too dense for
  // this host was rasterised and inserted as a picture, and the warn is the
  // explanation. Counting every warn reported those in RED as "fell back to
  // native shapes", the opposite of what happened: it claimed the dangerous
  // thing had occurred when the guard against it had just worked, and steered
  // the user away from "Explode to native shapes" — the one control that turns
  // a picture back.
  // A chart whose picture the host refused was drawn as shapes: not rescued (its own sentence is in `leftOver`).
  const rescued = pictures.filter((p, i) => p.warn && p.png && !applied.perItem[i]?.pictureRefused).length;
  const degraded = pictures.filter((p) => p.warn && !p.png).length;
  // `no-config` only. `unknown-shape` here is a chart whose settings DID land
  // (the settle wrote them, or its own look at the slide was blind and could not say they
  // had not: `afterSettle`) and whose new shape id was never read back: it is
  // editable by clicking it and the next Same Scale finds it, so the sentence
  // below, which ends in "Undo restores them", would send the person to revert a
  // rescale that worked.
  // But the pane's OWN chart coming back that way is one it has just let go of
  // (see `followRescale`), and that needs saying, as Update and Explode say it.
  // `no-config` for it is already in the sentence above.
  /**
   * ONE NOTE, NOT THREE. These used to be posted one after another into a
   * single slot, so the last silently erased the others — and each opened with
   * "Same scale applied" because each was written to stand alone. Composed,
   * the base says that once and the clauses qualify it, which is why both lost
   * their prefix. See `sameScaleNote`.
   */
  const said = sameScaleNote({
    base: t("Same scale applied to {n} charts (max {max}).", { n: applied.length, max }),
    held,
    rescued: rescued
      ? tn(
          rescued,
          '1 chart was too dense for this host and went in as a picture — "Explode to native shapes" turns it back in the desktop app.',
          '{n} charts were too dense for this host and went in as pictures — "Explode to native shapes" turns them back in the desktop app.',
          { n: rescued },
        )
      : "",
    degraded: degraded
      ? tn(degraded, "1 image chart fell back to native shapes.", "{n} image charts fell back to native shapes.", {
          n: degraded,
        })
      : "",
    // Work the user asked for that did not happen: the deck is not entirely on
    // one scale, and a retry will not change that. And charts that WERE
    // rescaled and came back without their config: counted in `applied`, and
    // no longer SSF charts, so the next Same Scale cannot find them.
    setback: [skipped, leftOver, paneLostSentence(paneLost), lostSettingsSentence(applied)].filter(Boolean).join(" "),
    // After the setbacks, and no part of them: it must not turn a note that has none into an error.
    unconfirmed: unconfirmedSentence(applied, paneLost === "unknown-shape"),
  });
  note(said.text, said.status);
}

/**
 * Charts that were rescaled and came back without their settings: counted in `applied`, and no longer SSF charts, so the next
 * Same Scale cannot find them. `no-config` only: `unknown-shape` is a chart whose settings landed (see `saySameScaleApplied`).
 * Every ending that reached a chart says this, so it is built once.
 */
function lostSettingsSentence(applied: UpdatedTargets): string {
  const lostSettings = applied.filter((x) => x.lost === "no-config");
  const uneditable = lostSettings.length;
  if (!uneditable) return "";
  // Where an old chart may still be on the slide, Undo is not what restores it: the promise is left out for all of them.
  if (lostSettings.some(oldMayStay))
    return tn(
      uneditable,
      "1 chart was rescaled, but PowerPoint would not save its settings back onto it — it is no longer editable from the pane.",
      "{n} charts were rescaled, but PowerPoint would not save their settings back onto them — they are no longer editable from the pane.",
      { n: uneditable },
    );
  return tn(
    uneditable,
    "1 chart was rescaled, but PowerPoint would not save its settings back onto it — it is no longer editable from the pane. Undo (Ctrl+Z) restores it.",
    "{n} charts were rescaled, but PowerPoint would not save their settings back onto them — they are no longer editable from the pane. Undo (Ctrl+Z) restores them.",
    { n: uneditable },
  );
}

/** The pane's own chart was rescaled and PowerPoint would not say where it landed: its button turns to Insert, and a press would add a copy. */
function paneLostSentence(paneLost: EditTarget["lost"] | undefined): string {
  return paneLost === "unknown-shape"
    ? t(
        "The chart open in the pane was rescaled, but PowerPoint would not say where it landed, so the pane has lost track of it. Click the chart and press Edit it to carry on.",
      )
    : "";
}

/** What every ending of a run knows of the charts it reached: said by `reachedSentences`, once, whichever way the run ended. */
interface RunFacts {
  applied: UpdatedTargets;
  total: number;
  skipped: string;
  leftOver: string;
  paneLost: EditTarget["lost"] | undefined;
}

/**
 * What a run says about the charts it reached, in the one order every ending uses: how many were rescaled (a stall says it only when
 * some were, a Stop also "Nothing was changed." when nothing was and nothing was left on the slide, the "reached n of m" note has its own
 * count), what was left out, what the run left on the slide, the pane's own chart it lost track of, the charts that lost their settings
 * and those that were not confirmed. The success note composes the same facts (`saySameScaleApplied`).
 */
function reachedSentences(f: RunFacts, count: "stopped" | "stalled" | "missed"): string[] {
  const how = stoppedRunSentence(f.applied, f.total);
  const counted = count !== "missed" && (how.written || (count === "stopped" && !f.leftOver));
  return [
    counted ? how.text : "",
    f.skipped,
    f.leftOver,
    paneLostSentence(f.paneLost),
    lostSettingsSentence(f.applied),
    unconfirmedSentence(f.applied, f.paneLost === "unknown-shape"),
  ].filter(Boolean);
}

/**
 * How far a stopped run got, from what is known: the charts whose write was answered and confirmed are counted, one whose write was
 * not confirmed is counted as neither, and a run that wrote nothing at all says so.
 */
function stoppedRunSentence(applied: UpdatedTargets, total: number): { text: string; written: number } {
  const unsure = new Set([...applied.unconfirmed, ...applied.settingsGone]);
  const written = applied.perItem.filter((p, k) => p != null && !unsure.has(k)).length;
  if (written) return { text: t("Rescaled {n} of {total} charts.", { n: written, total }), written };
  return { text: unsure.size ? "" : t("Nothing was changed."), written };
}

async function runSameScale(scope: "deck" | "selection") {
  const plan = await prepareSameScale(scope).catch((err: unknown) => {
    if (!isStopped(err)) sayNothingChanged(err);
    throw err;
  });
  if (!plan) return;
  const { rescaled, skipped } = plan;
  const outcome = await redrawAndSweep(rescaled);
  const { applied, fails } = outcome;
  // Before any of the early returns below: the pane's chart may have been
  // redrawn under a new id whichever way this ends.
  const paneLost = followRescale(rescaled, applied);
  // What the run left on the slides: the old shapes of a chart it replaced without being able to list them.
  const leftOver = shapesLeftIn(applied);
  // Charts the host silently declined to resolve at all.
  //
  // `updateChartsInSlides` drops those — its `live`/`alive` filters are early
  // returns rather than throws, so `onFailed` never fires and `stalled` stays
  // empty. A stalled chart IS in the returned array (it comes back with its old
  // target), so these two counts never double-report the same chart. The
  // success note used to say `parsed.length`, the charts REQUESTED, which is
  // how a run that rescaled one of six reported six with nothing else said.
  //
  // Counted on the list, not on `applied.perItem`, on purpose: the answer's
  // `null`s are these charts AND the ones a Stop came before and the ones that
  // stalled before their delete — a Stop is `guard`'s to report and a stall is
  // already in `stalled` — so counting them all would report one chart twice.
  // For a run that reaches the success and "reached n of m" notes the two agree.
  const missed = rescaled.length - applied.length;
  const facts: RunFacts = { applied, total: rescaled.length, skipped, leftOver, paneLost };
  if (fails.stalled.length) {
    sayStalled(fails, facts, missed);
    return;
  }
  // Stopped part-way: the charts that were rescaled keep their new scale and the
  // rest keep their old one, so claiming the deck is now on one scale would be
  // false. `guard()` posts the "Stopped" note; this just declines to overwrite
  // it with a success message first. A Stop that landed MID-redraw took that
  // chart with it, which "anything already drawn was kept" does not say, so the
  // stop itself goes up and `guard` words it from what it carries.
  if (isStopRequested()) {
    // The old shapes of a chart it replaced are still on the slide whether or not the Stop landed mid-redraw, and the pane's own chart
    // may have been moved: said first, and `guard` adds the Stop sentence after it (a Stop inside a chart carries them in its lead).
    const reached = reachedSentences(facts, "stopped");
    if (fails.stoppedRedraw) {
      sayRemains(fails.stoppedRedraw, leftOver);
      for (const sentence of reached) sayOnStop(fails.stoppedRedraw, sentence);
      throw fails.stoppedRedraw;
    }
    // A run stopped before it wrote anything says it in one sentence: the guard's "anything already drawn was kept" would contradict it.
    if (reached[0] === t("Nothing was changed.")) {
      note([t("Stopped — nothing was changed."), ...reached.slice(1)].join(" "), "err");
      markStopSaid();
    } else if (reached.length) note(reached.join(" "), "err");
    return;
  }
  if (missed > 0) {
    sayMissed(facts, missed);
    return;
  }
  saySameScaleApplied(plan, outcome, paneLost, leftOver);
}

/**
 * Bring the pane back in step with a Same Scale that rewrote the chart it has
 * open.
 *
 * `runSameScale` read the targets it got back for a COUNT and nothing else, so
 * the pane learned of neither thing the rescale did to its chart:
 *
 *  - The chart was REDRAWN, which gives it a new shape id (the rescale changes
 *    the scene's node structure whenever the charts' extents differ much — the
 *    ordinary case). The pane kept the old id, so its next Update resolved a
 *    shape that was gone, wrote nothing, and said "That chart is no longer on the
 *    slide — insert it again". `runInsert` and `runExplode` both adopt the target
 *    they are handed back for exactly this reason, and say so in their comments;
 *    this batch path was the one that did not.
 *  - The chart now carries a `scale`, and the pane's copy of it did not. Landed
 *    IN PLACE, the id survives and the next Update succeeds with a green "Done."
 *    — by writing the pane's pre-rescale config back, which silently undid Same
 *    Scale on the one chart the user was looking at. Only the scale is taken
 *    over: the pane may hold edits the slide has not seen, and replacing its
 *    config wholesale would throw them away.
 *
 * The list `applied` is the targets the renderer resolved, and a chart the host
 * dropped leaves a gap in it — so an entry can be matched to its chart by
 * position only where nothing was dropped. That used to be the whole deck: with
 * any chart missing anywhere the pane was left as it was, and "as it was" is a
 * dead id whenever the pane's own chart was one of those that WERE redrawn — the
 * host declining a different chart, or the user deleting one mid-run, is enough.
 * The next Update then said "That chart is no longer on the slide", flipped to
 * "Insert into slide", and pressing it put a second copy on the slide; a retry
 * of Same Scale could not help, because it matches on the id the pane no longer
 * has.
 *
 * Matching WITHIN the chart's slide settled every slide but the one with two or
 * more asked charts and a partial answer, where the list could not say which of
 * them had been dropped and the pane was left as it was, with a note that it
 * could not tell. `applied.perItem` says. It holds one answer for every chart
 * asked, in the order asked — the new target of one that was written, `null` for
 * one the renderer never touched — so the pane's chart is read off its own place
 * in it, whatever happened to the others on its slide or off it:
 *
 *  - written: the pane adopts the new target and the scale;
 *  - `null`: the pane is left alone. Its target is still live, and its copy of
 *    the config never got the scale — a chart a Stop came before used to be
 *    handed both, because the list carries it with the target it went in with;
 *  - written and spent (`lost`): the pane lets go of it.
 *
 * Matched against what the pane holds NOW rather than when this started: the
 * user may have opened another chart while it ran, and that chart's target is
 * the stale one only if it was read before its redraw.
 */
function followRescale(
  rescaled: { target: EditTarget; cfg: ChartConfig; was: ChartConfig["scale"] }[],
  applied: UpdatedTargets,
): EditTarget["lost"] | undefined {
  // Every chart the run redrew, the pane's or not: its undo entries follow it, or lose it when it is spent. The pane's own is
  // let go of below, which answers why.
  rescaled.forEach((c, k) => {
    const to = applied.perItem[k];
    if (to && !to.lost) {
      followTarget(c.target, to);
      rescaleHeld(to, c.was, c.cfg.scale);
    } else if (to && !sameChart(c.target, state.editTarget)) dropTarget(c.target);
  });
  const i = rescaled.findIndex((c) => sameChart(c.target, state.editTarget));
  if (i < 0) return undefined;
  const back = applied.perItem[i];
  if (!back) return undefined;
  // Redrawn and not something the pane can come back to — the same two reasons
  // `runInsert` lets go of a lost target. The old id names a shape this very
  // batch deleted. Said by the caller, which is why this answers which it was:
  // let go of in silence, the button turned into Insert and the next press put
  // a second copy of the chart on the slide.
  if (back.lost) {
    dropTarget(rescaled[i].target);
    return back.lost;
  }
  state.editTarget = back;
  // The scale only over a pane that still held the slide's own, as the size is
  // (below). A scale the person typed and has not pushed, before Same Scale or
  // while it ran, is theirs: written over, the next key turned the 30 being typed
  // into 305 (the box is rewritten under the cursor).
  const scaleText = (n: number | undefined) => (n != null ? String(n) : "");
  const was = rescaled[i].was;
  if (state.scaleMin === scaleText(was?.min) && state.scaleMax === scaleText(was?.max)) {
    const scale = rescaled[i].cfg.scale;
    state.scaleMin = scaleText(scale?.min);
    state.scaleMax = scaleText(scale?.max);
    state.scaleAutoMin = (scale as StoredScale | undefined)?.autoMin;
    state.scaleAutoMax = (scale as StoredScale | undefined)?.autoMax;
    // The two scale boxes, in place. This was `renderOptions()`, which rebuilds the
    // whole panel and so destroyed whichever control had focus: Same Scale runs
    // for seconds, someone types a footnote meanwhile, and their next keystrokes
    // went to the page. The scale is all that changed here, so only its two boxes
    // are written: see `refreshNumberBoxes`.
    refreshNumberBoxes(["scaleMin", "scaleMax"]);
  }
  // The pane is learning what the slide now shows, not editing it: drawn, but
  // not pushed back by Auto-update. (`adoptKeptSize` draws too, at the size.)
  //
  // The kept size only over a pane whose size is the one this rescale drew from,
  // the slide's own. A different one is a size the person typed and has not
  // pushed, before Same Scale or while it ran, and "only the scale is taken over"
  // above is the promise that it survives. Same rule as `runInsert` and Explode.
  const drewAt = rescaled[i].cfg;
  const paneHeldSlideSize =
    state.width === clampDim(drewAt.width, DEFAULT_SIZE.width) &&
    state.height === clampDim(drewAt.height, DEFAULT_SIZE.height);
  if (back.size && paneHeldSlideSize) adoptKeptSize(back);
  else drawPreview();
}
