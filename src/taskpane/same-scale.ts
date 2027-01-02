import { isPareto } from "../core/authored-number";
import { authoredScale, pinExtent, usablePin, valueExtent } from "../core/chart";
import { plainParts } from "../core/config-parts";
import { estimateNodeCount, paddedGridCells } from "../core/node-estimate";
import { MAX_PART_IDS } from "../render/chart-tags";
import { niceEnds } from "../core/format";
import { drawsBump, drawsSparkline } from "../core/layout/line";
import { PRESSED_CHART_LOST, PRESSED_SELECTION_UNREAD, type PressedSelection } from "./pressed-selection";
import type { ChartConfig } from "../core/types";
import type { Scene } from "../core/scene";
import { buildStoredScene, isBuildable } from "../render/scene-limit";
import {
  isStopped,
  isStopRequested,
  untilStopped,
  mayNotMatchOf,
  untouchedOf,
  listChartsInDeck,
  listChartsInSelection,
  scanGap,
  scanIsComplete,
  updateChartsInSlides,
  type DeckScan,
  type EditTarget,
  type InsertOptions,
  type UpdatedTargets,
  atSlideSize,
  type OnSlideSize,
} from "../render/powerpoint";
import { chartPicture, rescueStands } from "./chart-picture";
import { collectRedrawFailures, namesList, unchangedSentences } from "./same-scale-failures";
import { oldMayStay, sayNothingChanged, sayOnStop, sayRemains, shapesLeftIn } from "./failed-draw";
import { adoptKeptSize, drawnSize, dropTarget, followTarget, holdTarget } from "./edit-target";
import { inPaneLanguage, t, tn, type StringKey } from "./i18n";
import { refreshNumberBoxes } from "./number-box-values";
import { sameChart, state } from "./pane-state";
import { drawPreview } from "./preview";
import { tagName, sayTooLargeToRead } from "./selection-load";
import { markStopSaid, note } from "./status";
import { maxOf, minOf, pushAll } from "../core/agg";

/**
 * Same scale: give every chart that can share an axis in the deck (or the selection) one
 * shared axis range, redraw them, and say how many made it.
 */

/**
 * What Same Scale did, then what it cost: one sentence for one note slot. The applied count comes first and the
 * qualifiers follow, so a run with several keeps its numbers.
 *
 * Takes translated text (each clause is its own catalogue key) and only joins. Only `degraded` and `setback` make
 * the note red; a rescue (a chart that went in as a picture) is the guard working, not a failure.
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
 * The charts Same Scale can put on one scale, read from the tags the scan found, and the sentence about the ones it
 * could not read (empty when there were none).
 *
 * A chart that cannot be read is left out, not a reason to stop: `valueExtent` runs `normalizeConfig`, which throws
 * on purpose for a config it cannot draw, and a deck-wide scan can list a group whose tag is not a chart config.
 * A chart with no value axis (a pie) answers null and is passed over silently; one with an axis the run cannot set
 * (`keepsOwnScale`) is counted, and one that throws is named in the note.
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
      cfg = plainParts(JSON.parse(c.configJson) as ChartConfig);
      // A chart that could never be built is left out before anything walks it, so `rescaleCharts` does not build
      // every other scene twice.
      if (!isBuildable(cfg)) {
        undrawable.push(tagName(cfg));
        continue;
      }
      // The padded grid is charged first, to every chart looked at, whatever `valueExtent` would answer:
      // `normalizeData` pads every series to the category count, a cost no node estimate sees. The run is refused
      // at the chart whose grid passes `SAME_SCALE_CELL_BUDGET`, before that chart is read.
      cells += paddedGridCells(cfg);
      if (cells > SAME_SCALE_CELL_BUDGET) {
        tooLarge = true;
        break;
      }
      // Sized BEFORE `valueExtent`, which walks every value, so a deck past the budget is refused at the chart that
      // passes it. A chart with no value axis never counts toward the nodes, so it only decides the matter once it
      // would tip the total.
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
  isPareto(cfg) ||
  drawsBump({ ...cfg, decorations: cfg.decorations ?? {} }) ||
  ["combo", "radar", "violin", "candlestick"].includes(cfg.kind) ||
  !!(cfg.multiples && drawsSparkline(cfg));

function ownScaleSentence(n: number): string {
  return n
    ? tn(
        n,
        "1 chart keeps its own scale: a Pareto, bump, radar, violin or candlestick chart, a combo whose lines have their own axis, or a table of sparklines, takes no part in Same scale.",
        "{n} charts keep their own scale: Pareto, bump, radar, violin and candlestick charts, combos whose lines have their own axis, and tables of sparklines, take no part in Same scale.",
        { n },
      )
    : "";
}

/**
 * A chart's stored scale as Same scale leaves it. `autoMin` and `autoMax` are the bounds Same scale itself wrote,
 * kept beside `min` and `max` in the tag and ignored by the engine. A bound with no mark beside it is taken to be
 * the user's.
 */
export type StoredScale = NonNullable<ChartConfig["scale"]> & { autoMin?: number; autoMax?: number };

type Extent = NonNullable<ReturnType<typeof valueExtent>>;
type Parsed = { target: EditTarget; cfg: ChartConfig; extent: Extent };

// A stacked column's extent is the sum of its series, so the union carries float noise (0.1 + 0.2); twelve
// significant digits is below anything a chart can show and above the noise.
const tidy = (n: number) => Number(n.toPrecision(12));

/**
 * The ends the user SET, as the chart is drawn with them. One this feature wrote (`autoMin` names it and it still equals `min`)
 * is not one the user set: it follows the data again. Nor is one the chart's data cannot live in, which `buildChart` drops:
 * each end is judged on its own, as it must stand once Same scale has rewritten the other. Judged together, a set minimum
 * the data cannot live over was kept for the sake of the maximum beside it, and dropped on the next press.
 */
function ownEnds({ cfg }: Parsed): { min?: number; max?: number } {
  const stored = cfg.scale as StoredScale | undefined;
  const own = (v?: number, auto?: number) => (v !== undefined && v !== auto ? tidy(v) : undefined);
  const drawn = authoredScale(stored);
  const set = { min: own(drawn?.min, stored?.autoMin), max: own(drawn?.max, stored?.autoMax) };
  const range = set.min === undefined && set.max === undefined ? null : pinExtent(cfg);
  if (!range) return set;
  return { min: usablePin({ min: set.min }, range).min, max: usablePin({ max: set.max }, range).max };
}

/**
 * The minimum the charts share. Each starts from its own `bound`, but a set minimum above the shared one gives way, and
 * the chart's own numbers then count: all of them where no chart set that shared minimum (the chart's own is then written
 * as ours), and only the negative ones under it where one did. Taken until it stops moving, as each step down can make
 * another chart's minimum give way.
 */
function sharedFloorOf<T>(
  charts: T[],
  set: (c: T) => number | undefined,
  data: (c: T) => number,
  bound: (c: T) => number,
): number {
  let floor = minOf(charts.map(bound));
  for (;;) {
    const someSet = charts.some((c) => set(c) === floor);
    const reach = (c: T) => {
      const own = set(c);
      const gives = own !== undefined && own > floor && (!someSet || data(c) < Math.min(0, floor));
      return gives ? data(c) : bound(c);
    };
    const next = minOf(charts.map(reach));
    if (!(next < floor)) return floor;
    floor = next;
  }
}

/**
 * Pin every chart to the union of their extents and build its scene. Nothing is written here.
 *
 * A chart whose scene cannot be built (a damaged config can throw out of `buildChart`) is left out, named in
 * `skipped`, and the union is taken again over the rest, so no chart carries a bound that came from one that was
 * not drawn.
 * The shared scale is applied FIRST and the scenes built after: building inside the same map would capture the
 * pre-scale scene.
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
  const ends = new Map(all.map((c) => [c, ownEnds(c)]));
  const setMin = (c: Parsed) => ends.get(c)!.min;
  // The same for a MAXIMUM the user set (a score chart pinned at 100).
  const setMax = (c: Parsed) => ends.get(c)!.max;
  const dropped: string[] = [...undrawable];
  let live = all;
  let heldBy: Parsed[];
  for (;;) {
    // A minimum the user SET is part of what that chart says (a truncated axis). Each chart's bound is its own set
    // minimum where it has one; the shared minimum is the lowest bound, written when below zero or when a chart set
    // it. When a lower automatic bound wins, the shared axis cannot start at the set one and the minimum stays
    // automatic.
    // A logarithmic axis has no zero: such charts share a foot of their own, the lowest any of them needs or was set to.
    const isLog = (c: Parsed) => c.extent.logMin !== undefined;
    const setFoot = (c: Parsed) => (isLog(c) && setMin(c)! > 0 ? setMin(c) : undefined);
    const logMin = tidy(
      sharedFloorOf(
        live.filter(isLog),
        setFoot,
        (c) => c.extent.logMin!,
        (c) => setFoot(c) ?? c.extent.logMin!,
      ),
    );
    const linear = live.filter((c) => !isLog(c));
    // A box plot, slope chart or sparkline starts near its lowest value, each at its own: with one in the set the shared minimum is always written.
    // A set minimum over zero is no bound for a chart that has negative numbers: they are part of what it shows.
    const bound = (c: Parsed) => {
      const data = c.extent.low ?? c.extent.min;
      const set = setMin(c);
      return set === undefined || (set > 0 && data < 0) ? data : set;
    };
    const lowest = tidy(sharedFloorOf(linear, setMin, (c) => c.extent.low ?? c.extent.min, bound));
    const wasSet = linear.some((c) => setMin(c) === lowest);
    const logSet = live.some((c) => setFoot(c) === logMin);
    const offZero = linear.some((c) => c.extent.low !== undefined);
    // Where the data decide, the ends are the ones an axis of its own would take: past the values, on a labelled line.
    const nice = niceEnds(lowest, maxOf(live.map((c) => c.extent.max)));
    const min = wasSet || !linear.length ? lowest : nice.min;
    const keepMin = min < 0 || wasSet || offZero;
    // The shared maximum is the largest of every extent and every set maximum.
    const rawMax = tidy(maxOf(live.map((c) => c.extent.max)));
    const dataMax = linear.length ? Math.max(rawMax, nice.max) : rawMax;
    const max = tidy(maxOf([dataMax, ...live.map((c) => setMax(c) ?? dataMax)]));
    // Charts whose own set maximum is above every extent: the ones that decided the axis.
    heldBy = max > dataMax ? live.filter((c) => setMax(c) === max) : [];
    const rescaled: { target: EditTarget; cfg: ChartConfig; was: ChartConfig["scale"]; scene: Scene }[] = [];
    const failed: Parsed[] = [];
    for (const c of live) {
      // A bound that is not the chart's own set one was written by us: remembered, so the next run can tell and it follows the data.
      const foot = isLog(c) ? logMin : keepMin ? min : undefined;
      // A set minimum that gives way to a lower SET one stays yours: marked as ours, the next run would drop both.
      const own = isLog(c) ? setFoot(c) : bound(c) === setMin(c) ? setMin(c) : undefined;
      // One at or over zero that the axis has to start below no longer says where this chart is cut off: ours then.
      const stillSet = own !== undefined && (isLog(c) ? logSet : wasSet && !(own >= 0 && lowest < 0));
      const wrote = foot !== undefined && !stillSet && (isLog(c) ? setFoot(c) : setMin(c)) !== foot;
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
  return tn(
    names.length,
    "The maximum {max} comes from the Axis scale max set on {which}, so the axis does not follow the data — clear that box to let it.",
    "The maximum {max} comes from the Axis scale max set on {n} charts, {which}, so the axis does not follow the data — clear those boxes to let it.",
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
 * The most shapes (by core's estimate) one Same Scale run builds scenes for: 16 x `MAX_PART_IDS`, 2,097,152.
 *
 * `rescaleCharts` builds every scene up front and keeps them until the redraw is done, in one synchronous run that
 * Stop cannot interrupt, so the total is bounded as well as each chart alone. Building costs about a microsecond
 * per estimated node, so the budget is a build of about a second.
 * The estimate does not price the padded grid of a sparse chart: `SAME_SCALE_CELL_BUDGET` bounds that.
 */
export const SAME_SCALE_NODE_BUDGET = 16 * MAX_PART_IDS;

/**
 * The most padded grid cells (categories x series, `paddedGridCells`) one Same Scale run may look at: 8 x
 * `MAX_PART_IDS`, 1,048,576, exactly one chart at the grid caps (4096 x 256).
 *
 * `normalizeData` pads every series to the category count, so each chart read costs its whole grid in `valueExtent`
 * and in the build, whatever the cells hold, and the node budget cannot see that. Every chart looked at is charged
 * BEFORE it is read, whatever the read answers.
 */
export const SAME_SCALE_CELL_BUDGET = 8 * MAX_PART_IDS;

/**
 * What one chart adds to the budget: core's estimate of its nodes, or the most one chart may hold when that is not a number.
 *
 * A chart `buildStoredScene` would refuse alone adds nothing: it is skipped as "could not draw", and counting it
 * would let one forged tag refuse a deck of good charts.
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
 * What to do about a short deck scan, by cause: a slide or shape that would not answer may answer on a retry; a
 * chart inside a group needs ungrouping; a chart past the read budget is left out again on every retry, so the
 * advice is the selection.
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
  selection: PressedSelection | undefined,
): Promise<{ target: EditTarget; configJson: string }[] | undefined> {
  const atPress = scan ? undefined : await selection?.charts();
  if (atPress === "lost" || atPress === "unread") {
    note(atPress === "lost" ? PRESSED_CHART_LOST : PRESSED_SELECTION_UNREAD, "err");
    return undefined;
  }
  if (Array.isArray(atPress)) return atPress;
  const picked = scan ? undefined : (atPress ?? (await listChartsInSelection()));
  if (scan && !scanIsComplete(scan)) {
    note(deckGapAdvice(scan), "err", { gap: inPaneLanguage(scanGap(scan)) });
    return undefined;
  }
  if (picked?.nested) {
    note(
      tn(
        picked.nested,
        "1 selected chart sits inside a group you made — ungroup it first, then try again. Nothing was changed.",
        "{n} selected charts were grouped by you — ungroup them first, then try again. Nothing was changed.",
        { n: picked.nested },
      ),
      "err",
    );
    return undefined;
  }
  if (picked?.overBudget === 1 && !(Array.isArray(picked.charts) ? picked.charts.length : picked.charts)) {
    sayTooLargeToRead();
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
  // A selection refused at the press has returned above, so what is left was read here.
  return scan ? scan.charts : (picked as Awaited<ReturnType<typeof listChartsInSelection>>).charts;
}

/**
 * The sentence for charts whose settings the settle could not confirm (`unknown-shape`). They were rescaled and are
 * most likely fine, so this is not the "no longer editable" sentence. The pane's own chart, when one of them, is
 * already said by `paneLostSentence` and not counted again.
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
 * Same scale, one chart at a time: each chart is drawn, proven whole, grouped and tagged, and its old chart removed
 * in a request context of its own, so one chart's failure or stall cannot touch the next, and a Stop is taken
 * between charts. A chart whose redraw fails stays as it was (the new chart is drawn first, see `draw-first.ts`)
 * and the rest go on. Where all of them failed, the note names each that PowerPoint refused; a failure nobody
 * named, or a Stop alone, is thrown for `guard` to word.
 * Answers like one `updateChartsInSlides` call over all of them: the targets, in order, and one answer per chart asked.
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
  /** True once `onFailed` has named a chart the host refused. */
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
      // A Stop is `guard`'s to word. A chart `onFailed` named comes back with its old target, as in a batch, so
      // `missed` does not count it twice; any other throw is left out of the targets, so the note counts it as missed.
      // A Stop that abandons the batch names no chart, yet says what it left on the slide: kept as for any other.
      if (isStopped(err) && !named && (untouchedOf(err) || mayNotMatchOf(err))) {
        named = true;
        onFailed(item, err);
      }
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
async function prepareSameScale(
  scope: "deck" | "selection",
  selection: PressedSelection | undefined,
): Promise<RescalePlan | undefined> {
  // A scan that could not see the whole deck is refused in `chartsToRescale`: the success sentence would claim a
  // shared scale the run cannot know.
  const scan = scope === "deck" ? await listChartsInDeck() : null;
  const charts = await chartsToRescale(scan, selection);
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
  /** Each chart's size as it was drawn before this run, in the order asked. */
  drawn: ReturnType<typeof drawnSize>[];
  fails: ReturnType<typeof collectRedrawFailures>;
}

/**
 * A picture has no shapes for the redraw to take a hand resize off, so it is read here: a picture chart keeps its size on
 * the slide as well as the shared scale. Asked of what will be drawn (`chartPicture` also makes a picture of a chart too
 * dense for shapes), and rasterised again at the size found. Answers the sizes, by the chart's place in the run.
 */
async function keepPictureSizes(rescaled: Rescaled, pictures: RedrawOutcome["pictures"]) {
  const sizes: (OnSlideSize["size"] | undefined)[] = [];
  for (const [k, c] of rescaled.entries()) {
    // A Stop ends the reads at once, also on one the host does not answer; the redraws below take none of them.
    if (isStopRequested()) break;
    const sized = pictures[k].png ? await untilStopped(atSlideSize(c.cfg, c.target), null) : null;
    if (!sized?.size) continue;
    c.cfg = sized.cfg;
    c.scene = buildStoredScene(sized.cfg);
    pictures[k] = await chartPicture(c.cfg, c.scene);
    sizes[k] = sized.size;
  }
  return sizes;
}

/**
 * Rasterise the image-mode charts and redraw every chart one at a time. A chart whose redraw fails is left as it was (the new chart is
 * drawn beside the old one first), and `fails` says which.
 */
async function redrawAndSweep(rescaled: Rescaled): Promise<RedrawOutcome> {
  // Rasterise every image-mode chart before any redraw starts: awaiting a canvas inside a request context is slow
  // and unsafe.
  const pictures = await Promise.all(rescaled.map((c) => chartPicture(c.cfg, c.scene)));
  const drawn = rescaled.map((c) => drawnSize(c.cfg));
  const sizes = await keepPictureSizes(rescaled, pictures);
  const fails = collectRedrawFailures();
  const applied = await updateOneByOne(
    rescaled.map((c, i) => ({
      scene: c.scene,
      target: c.target,
      opts: { tagData: JSON.stringify(c.cfg), pictureBase64: pictures[i].png },
    })),
    fails.onFailed,
  );
  applied.perItem.forEach((to, k) => {
    if (to && sizes[k]) to.size ??= sizes[k];
  });
  return { applied, pictures, drawn, fails };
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
        "Same scale reached {n} of {total} charts — 1 is no longer on the slide, or PowerPoint would not answer for it. The deck is not on one scale; try again.",
        "Same scale reached {n} of {total} charts — {missed} are no longer on the slide, or PowerPoint would not answer for them. The deck is not on one scale; try again.",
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
  // `warn` alone is not a failure: `chartPicture` returns a warn WITH a png on its success path (the web
  // auto-picture rescue), and counting it as a fallback would steer the user away from "Explode to native shapes",
  // the control that turns a picture back.
  // A chart whose picture the host refused was drawn as shapes: not rescued (its own sentence is in `leftOver`).
  const rescued = pictures.filter((p, i) => rescueStands(p, applied.perItem[i] ?? {})).length;
  const degraded = pictures.filter((p) => p.warn && !p.png).length;
  /** One note, not three: the base says "Same scale applied" once and the clauses qualify it. See `sameScaleNote`. */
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
    // Work the user asked for that did not happen: skipped charts, and charts rescaled that came back without
    // their config.
    setback: [skipped, leftOver, paneLostSentence(paneLost), lostSettingsSentence(applied)].filter(Boolean).join(" "),
    // After the setbacks, and no part of them: it must not turn a note that has none into an error.
    unconfirmed: unconfirmedSentence(applied, paneLost === "unknown-shape"),
  });
  note(said.text, said.status);
}

/**
 * Charts that were rescaled and came back without their settings: counted in `applied`, and no longer SSF charts,
 * so the next Same Scale cannot find them. `no-config` only: `unknown-shape` is a chart whose settings landed.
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
 * What a run says about the charts it reached, in the one order every ending uses: how many were rescaled (`count`
 * says which endings add it), what was left out, what the run left on the slide, the pane's own chart it lost track
 * of, the charts that lost their settings and those not confirmed.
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

/**
 * Set Same Scale: pin every chart that can share an axis (in the deck, or just the selected ones) to the union of
 * their extents and re-render them.
 */
export async function doSameScale(scope: "deck" | "selection" = "deck", selection?: PressedSelection) {
  const plan = await prepareSameScale(scope, selection).catch((err: unknown) => {
    if (!isStopped(err)) sayNothingChanged(err);
    throw err;
  });
  if (!plan) return;
  const { rescaled, skipped } = plan;
  const outcome = await redrawAndSweep(rescaled);
  const { applied, fails } = outcome;
  // Before any of the early returns below: the pane's chart may have been redrawn under a new id whichever way this
  // ends.
  const paneLost = followRescale(rescaled, applied, outcome.drawn);
  // What the run left on the slides: the old shapes of a chart it replaced without being able to list them.
  const leftOver = shapesLeftIn(applied);
  // Charts the host silently declined to resolve at all: `updateChartsInSlides` drops those without calling
  // `onFailed`, so `stalled` stays empty. A stalled chart comes back in the list with its old target, so the two
  // counts never report one chart twice. Counted on the list, not on `applied.perItem`, whose `null`s also include
  // charts a Stop came before.
  const missed = rescaled.length - applied.length;
  const facts: RunFacts = { applied, total: rescaled.length, skipped, leftOver, paneLost };
  if (fails.stalled.length) {
    sayStalled(fails, facts, missed);
    return;
  }
  // Stopped part-way: the rescaled charts keep their new scale and the rest their old one, so the success sentence
  // would be false. `guard()` posts the "Stopped" note; a Stop that landed MID-redraw took that chart with it, so
  // the stop is thrown and `guard` words it from what it carries.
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
 * Bring the pane back in step with a Same Scale that rewrote the chart it has open.
 *
 * The rescale redraws the chart under a new shape id and gives it a `scale` the pane's copy lacks. Left alone, the
 * next Update resolves a shape that is gone, or writes the pane's pre-rescale config back and silently undoes the
 * rescale. Only the scale is taken over: the pane may hold edits the slide has not seen.
 *
 * The pane's chart is found by its own place in `applied.perItem`, which holds one answer per chart asked, in
 * order, so a chart dropped elsewhere does not matter:
 *
 *  - written: the pane adopts the new target and the scale;
 *  - `null`: the pane is left alone, its target is still live and its config never got the scale;
 *  - written and spent (`lost`): the pane lets go of it.
 *
 * Matched against what the pane holds NOW, not when the run started: the user may have opened another chart meanwhile.
 */
function followRescale(
  rescaled: { target: EditTarget; cfg: ChartConfig; was: ChartConfig["scale"] }[],
  applied: UpdatedTargets,
  drawn: RedrawOutcome["drawn"],
): EditTarget["lost"] | undefined {
  // Every chart the run redrew, the pane's or not: its undo entries follow it, or lose it when it is spent. The pane's own is
  // let go of below, which answers why.
  rescaled.forEach((c, k) => {
    const to = applied.perItem[k];
    if (to && !to.lost) {
      const size = drawnSize(c.cfg);
      followTarget(c.target, to, { ...drawn[k], scale: c.was }, { ...size, scale: c.cfg.scale });
    } else if (to && !sameChart(c.target, state.editTarget)) dropTarget(c.target);
  });
  const i = rescaled.findIndex((c) => sameChart(c.target, state.editTarget));
  if (i < 0) return undefined;
  const back = applied.perItem[i];
  if (!back) return undefined;
  // Redrawn and not something the pane can come back to: the old id names a shape this batch deleted. Said by the
  // caller, hence the return: let go of in silence, the button would turn into Insert and the next press would add a
  // second copy.
  if (back.lost) {
    dropTarget(rescaled[i].target);
    return back.lost;
  }
  holdTarget(back);
  // Each end only over a box that still holds the slide's own: a number the person typed and has not pushed is theirs,
  // and the other end left behind would undo the rescale at the next Update.
  const scaleText = (n: number | undefined) => (n != null ? String(n) : "");
  const was = rescaled[i].was;
  const scale: StoredScale | undefined = rescaled[i].cfg.scale;
  const { scaleMin, scaleMax } = state;
  if (scaleMin === scaleText(was?.min)) {
    state.scaleMin = scaleText(scale?.min);
    state.scaleAutoMin = scale?.autoMin;
    refreshNumberBoxes({ scaleMin });
  }
  if (scaleMax === scaleText(was?.max)) {
    state.scaleMax = scaleText(scale?.max);
    state.scaleAutoMax = scale?.autoMax;
    refreshNumberBoxes({ scaleMax });
  }
  // The pane is learning what the slide shows, not editing it: drawn, but not pushed back by Auto-update.
  // (`adoptKeptSize` draws too.) The slide's own size stands for the pane's at the start: a different one was typed
  // and not pushed, and "only the scale is taken over" promises it survives.
  if (back.size) adoptKeptSize(back, drawn[i]);
  else drawPreview();
}
