/**
 * What an in-place update that stopped part-way left on the slide, and getting it to one scene.
 *
 * An in-place update writes a chart's changed shapes in syncs of six and then its tags. A sync the host never answers may or may not
 * have run (live, 2026-12-23: 34 of 40 shapes written, one sync silent, and the segment heights afterwards were 52, 51, 60, 71.4 for
 * values 34, 40, 47, 56), so the chart is then neither scene, and "the update failed, so nothing was changed" is no longer a thing
 * anyone knows. Every path that said so for such a chart (the redraw's "untouched" note, Same scale's "unchanged") said it from the
 * failure alone. This module is what says it from the SHAPES.
 *
 * ── WHAT IT DOES ─────────────────────────────────────────────────────────────────────────────────────────────────────────────────
 * It reads the nodes the write touched in a FRESH context (the one that stalled is not trusted) and compares each with BOTH scenes
 * (`half-write-attrs.ts`: box, fill, line colour, text, font, rotation, whatever the plan writes, not only heights). Then:
 *
 * - every node new: finish it (config tag, scene tag, alt text, origin tag), and the update is a success;
 * - every node old: the chart is untouched, PROVEN, and the tags are made the old ones if the write got as far as the tags;
 * - a mix: carry on to the new scene with the missing nodes in small syncs (three), and if that does not answer, write the OLD
 *   scene back; a fresh read decides which one worked;
 * - nothing readable: say so, and write nothing (a host that does not answer reads will not answer writes either).
 *
 * A write that stalled may land LATE, after the read that said it had not. So the LAST read decides, and a verdict is only believed
 * when a second read, a moment later, agrees with it. Total waiting is bounded (`TOTAL_BUDGETS` host timeouts), two silences in a row
 * end it (a host that stopped answering is not asked again and again), and a Stop ends every wait and every write: after a Stop it
 * reads, and writes nothing.
 *
 * Whatever this cannot prove stays "may not match its data", which the note says in so many words (`markMayNotMatch`).
 */
import type { Scene } from "../core/scene";
import { sceneFingerprint } from "../core/scene-diff";
import { trace } from "../core/trace";
import { CHART_ORIGIN_TAG, CHART_SCENE_TAG, CHART_TAG } from "./chart-tags";
import { pauseMs } from "./draw-first";
import { cornerAfterEdit } from "./frame-origin";
import {
  judgeChart,
  judgeNode,
  queueAttrLoads,
  readAttrs,
  writtenAttrs,
  type AttrKey,
  type Attrs,
  type ChartVerdict,
  type NodeVerdict,
} from "./half-write-attrs";
import { boundedSync, isTimeout } from "./host-deadline";
import { ppRun } from "./host-run";
import { canRotate } from "./host-support";
import { BATCH_TIMEOUT_MS } from "./host-timing";
import { errorText } from "./office-error-text";
import { tagValue } from "./office-proxy-read";
import type { EditTarget } from "./render-types";
import { isStopRequested, untilStopped } from "./run-stop";
import { applyAltText, applyNodeInPlace } from "./shape-draw";
import type { WriteStarted } from "./shape-evidence";

/** The shapes of a chart as an in-place update maps them: the tagged shape, and `shapes[n]` drawing node `n`. */
export interface ChartShapes {
  old: PowerPoint.Shape;
  shapes: PowerPoint.Shape[];
}

/** Resolve the chart's shapes in the context it is given (a fresh one: the settle never trusts the context that stalled). */
export type Reread = (context: PowerPoint.RequestContext) => Promise<ChartShapes | undefined>;

/** What settling says of the chart. */
export type Settled = { verdict: "new"; landed: EditTarget } | { verdict: "old" } | { verdict: "mixed" | "unreadable" };

/**
 * How long, and how often. Mutable only so the tests can shrink the pause; held on `globalThis` for the reason `settleTiming` is.
 * `confirmMs` is the gap before the second read that must agree; `passes` bounds the reads.
 */
export const halfWriteTiming: { confirmMs: number; passes: number } = ((
  globalThis as Record<string, unknown>
).__ssfHalfWriteTiming ??= {
  // No pause under vitest (the fake answers at once and a test that wants a late landing counts syncs, not milliseconds).
  confirmMs: globalThis.process?.env?.VITEST ? 0 : 1_500,
  passes: 6,
}) as { confirmMs: number; passes: number };

/** How many host timeouts the whole settle may spend. */
const TOTAL_BUDGETS = 3;
/** Nodes per sync when carrying on or going back: smaller than an update's six, because a sync of six is what stalled. */
const REPAIR_WRITES_PER_SYNC = 3;

/** What one read of the chart said. */
interface Read {
  verdict: ChartVerdict;
  nodes: NodeVerdict[];
  /** Which config the tag holds: the new one, the old one, another, or the read did not say. */
  tag: "new" | "old" | "other" | "unknown";
  /** Where the corner is now, when it may have moved and the host said. */
  moved: EditTarget | "unreadable" | undefined;
}

const attrsOf = (w: WriteStarted, scene: Scene, k: number): Attrs =>
  writtenAttrs(scene.nodes[w.plan.changed[k]], w.plan.parts[k], { dx: w.dx, dy: w.dy });

/** The verdict of each node the write touched, from what its shape says. Pure over loaded shapes. */
function judgeNodes(w: WriteStarted, chart: ChartShapes): NodeVerdict[] {
  return w.plan.changed.map((n, k) => {
    const next = attrsOf(w, w.it.scene, k);
    const old = w.healing ? undefined : attrsOf(w, w.prev, k);
    const keys = [...new Set([...Object.keys(next), ...Object.keys(old ?? {})])] as AttrKey[];
    return judgeNode(next, old, readAttrs(chart.shapes[n], keys));
  });
}

/** The tag a read found: which of the two configs it holds. */
function tagState(w: WriteStarted, tag: PowerPoint.Tag | undefined): Read["tag"] {
  const v = tag ? tagValue(tag) : undefined;
  if (v === undefined) return "unknown";
  if (v === w.it.opts?.tagData) return "new";
  return v === w.was.config ? "old" : "other";
}

/** Whether `err` is the host not answering (as opposed to refusing). */
const silent = (err: unknown): boolean => isTimeout(err);

/**
 * Read the chart in a fresh context: the shapes the write touched (geometry and the tag in one sync, fill, line, text and font in a
 * second, because a host may refuse those loads and the geometry must not go with them). Undefined when the host would not say.
 */
async function readChart(w: WriteStarted, reread: Reread, budgetMs: number): Promise<Read | undefined> {
  try {
    return await ppRun(async (context) => {
      const chart = await reread(context);
      if (!chart) return undefined;
      const rotatable = canRotate();
      const tag = chart.old.tags.getItemOrNullObject(CHART_TAG);
      tag.load("value");
      if (w.cornerMayMove) chart.old.load("left,top");
      const perNode = w.plan.changed.map((n, k) => {
        const keys = [
          ...new Set([...Object.keys(attrsOf(w, w.it.scene, k)), ...Object.keys(attrsOf(w, w.prev, k))]),
        ] as AttrKey[];
        return { shape: chart.shapes[n], keys };
      });
      for (const { shape, keys } of perNode)
        queueAttrLoads(
          shape,
          keys.filter((key) => ["left", "top", "width", "height", "rotation"].includes(key)),
          rotatable,
        );
      await boundedSync(context, "reading the chart's shapes after an update stopped part-way", budgetMs);
      try {
        for (const { shape, keys } of perNode)
          queueAttrLoads(
            shape,
            keys.filter((key) => !["left", "top", "width", "height", "rotation"].includes(key)),
            rotatable,
          );
        await boundedSync(
          context,
          "reading the chart's fills, text and fonts after an update stopped part-way",
          budgetMs,
        );
      } catch (err) {
        // A host that refuses these loads has still answered the geometry; one that does not answer has answered nothing.
        if (silent(err)) throw err;
      }
      const nodes = judgeNodes(w, chart);
      const verdict = judgeChart(nodes);
      const moved = w.cornerMayMove ? cornerAfterEdit(w.it.target, chart.old, w.dx, w.dy) : undefined;
      return { verdict, nodes, tag: tagState(w, tag), moved } as Read;
    });
  } catch (err) {
    trace("draw", "could not read the chart after an update stopped part-way", {
      error: errorText(err),
      silent: silent(err),
    });
    return undefined;
  }
}

/** Write `nodes` (positions in the plan) at the scene `to`, `REPAIR_WRITES_PER_SYNC` per sync, in a fresh context. Throws what fails. */
async function writeNodes(
  w: WriteStarted,
  reread: Reread,
  to: "new" | "old",
  positions: number[],
  budgetMs: number,
): Promise<void> {
  if (!positions.length) return;
  await ppRun(async (context) => {
    const chart = await reread(context);
    if (!chart) throw new Error("the chart's shapes could not be found to write them");
    const scene = to === "new" ? w.it.scene : w.prev;
    for (let i = 0; i < positions.length; i += REPAIR_WRITES_PER_SYNC) {
      for (const k of positions.slice(i, i + REPAIR_WRITES_PER_SYNC)) {
        const n = w.plan.changed[k];
        applyNodeInPlace(chart.shapes[n], scene.nodes[n], w.dx, w.dy, w.opts, w.plan.parts[k]);
      }
      await boundedSync(
        context,
        to === "new" ? "carrying on writing the chart's remaining shapes" : "writing the chart's old shapes back",
        budgetMs,
      );
    }
  });
}

/** Write the tags of the scene `to` (and, for the new one, the alt text), in a fresh context. Throws what fails. */
async function writeTags(w: WriteStarted, reread: Reread, to: "new" | "old", budgetMs: number): Promise<void> {
  const config = to === "new" ? w.it.opts?.tagData : w.was.config;
  const scene = to === "new" ? sceneFingerprint(w.it.scene) : w.was.scene;
  if (config === undefined || scene === undefined)
    throw new Error("the chart's tags are not known, so they cannot be written");
  await ppRun(async (context) => {
    const chart = await reread(context);
    if (!chart) throw new Error("the chart's shapes could not be found to tag them");
    chart.old.tags.add(CHART_TAG, config);
    chart.old.tags.add(CHART_SCENE_TAG, scene);
    if (to === "new") applyAltText(chart.old, w.opts);
    await boundedSync(context, "writing the chart's tags after an update stopped part-way", budgetMs);
  });
}

/** The origin tag after a corner that moved, best effort: it is only what keeps a later edit from walking the chart. */
async function writeOrigin(w: WriteStarted, reread: Reread, moved: EditTarget, budgetMs: number): Promise<void> {
  try {
    await ppRun(async (context) => {
      const chart = await reread(context);
      if (!chart) return;
      chart.old.tags.add(CHART_ORIGIN_TAG, JSON.stringify([w.dx, w.dy, moved.left, moved.top]));
      await boundedSync(context, "writing the chart's origin tag after an update stopped part-way", budgetMs);
    });
  } catch (err) {
    trace("draw", "the origin tag of a finished update could not be written", { error: errorText(err) });
  }
}

const wait = (ms: number): Promise<void> => untilStopped(pauseMs(ms), undefined);

/** The plan positions whose node is not at the scene `at` (and could be anywhere): what a write to `at` has to fix. */
const notAt = (r: Read, at: "new" | "old"): number[] =>
  r.nodes.flatMap((v, k) => (v === at || v === "both" ? [] : [k]));

/**
 * Say which scene the chart is at, repairing it when `repair` and nothing has asked to stop. `repair: false` is the read that
 * judges a failed redraw: it finishes or restores the TAGS of a chart whose shapes are whole, and writes no shape.
 */
export async function settleHalfWrite(w: WriteStarted, reread: Reread, repair: boolean): Promise<Settled> {
  const started = Date.now();
  const left = () => Math.max(1, TOTAL_BUDGETS * BATCH_TIMEOUT_MS - (Date.now() - started));
  const budget = () => Math.min(BATCH_TIMEOUT_MS, left());
  let quiet = 0;
  let agreed: ChartVerdict | undefined;
  let last: Read | undefined;
  for (let pass = 0; pass < halfWriteTiming.passes && left() > 1 && quiet < 2; pass++) {
    const r = await readChart(w, reread, budget());
    if (!r) {
      quiet++;
      agreed = undefined;
      last = undefined;
      await wait(halfWriteTiming.confirmMs);
      continue;
    }
    quiet = 0;
    last = r;
    trace("draw", "read the chart after an update stopped part-way", {
      verdict: r.verdict,
      tag: r.tag,
      pass,
      healing: w.healing,
      nodes: count(r.nodes),
    });
    const stopped = isStopRequested();
    // Healing starts from a chart that was never the stored scene, so "old" is not a state it can be in: it is mixed.
    const verdict: ChartVerdict = w.healing && r.verdict === "old" ? "mixed" : r.verdict;
    if (verdict === "new" || verdict === "old") {
      const tagOk = r.tag === verdict;
      if (tagOk && agreed === verdict) return await finished(w, reread, verdict, r, budget());
      if (tagOk) {
        agreed = verdict;
        if (stopped) return await finished(w, reread, verdict, r, budget());
        await wait(halfWriteTiming.confirmMs);
        continue;
      }
      agreed = undefined;
      // The shapes are whole but the tag is not what they are: finishing it is one small sync. Not after a Stop.
      if (stopped || pass === halfWriteTiming.passes - 1) break;
      try {
        await writeTags(w, reread, verdict, budget());
      } catch (err) {
        if (silent(err)) quiet++;
        trace("draw", "the tags of a settled chart could not be written", { error: errorText(err) });
      }
      await wait(halfWriteTiming.confirmMs);
      continue;
    }
    agreed = undefined;
    if (!repair || stopped || pass === halfWriteTiming.passes - 1) break;
    const tried = await carryOn(w, reread, r, budget);
    quiet += tried.silences;
    // Nothing went in, either way: a read of the same chart would say the same, and the host's answer to a write is not changing.
    if (!tried.wrote) break;
    await wait(halfWriteTiming.confirmMs);
  }
  const state = last && last.verdict !== "unreadable" ? "mixed" : "unreadable";
  trace("draw", "the chart could not be proven to be either scene", { state, healing: w.healing });
  return { verdict: state };
}

/** A tally of verdicts, for the trace. */
function count(nodes: NodeVerdict[]): Record<string, number> {
  const out: Record<string, number> = {};
  for (const v of nodes) out[v] = (out[v] ?? 0) + 1;
  return out;
}

/**
 * Carry on to the new scene with the missing nodes; if the host does not answer that, write the old scene back (a chart that was
 * already half written has no old scene to go back to). Says how many silences it met (0, 1 or 2) and whether a write was answered.
 */
async function carryOn(
  w: WriteStarted,
  reread: Reread,
  r: Read,
  budget: () => number,
): Promise<{ silences: number; wrote: boolean }> {
  let silences = 0;
  try {
    await writeNodes(w, reread, "new", notAt(r, "new"), budget());
    return { silences, wrote: true };
  } catch (err) {
    if (silent(err)) silences++;
    trace("draw", "carrying on to the new scene did not answer", { error: errorText(err) });
  }
  if (w.healing || isStopRequested() || silences >= 2) return { silences, wrote: false };
  try {
    await writeNodes(w, reread, "old", notAt(r, "old"), budget());
    return { silences, wrote: true };
  } catch (err) {
    if (silent(err)) silences++;
    trace("draw", "writing the old scene back did not answer", { error: errorText(err) });
  }
  return { silences, wrote: false };
}

/** A verdict two reads agree on: the target the chart now has (for the new scene), after the origin tag a moved corner needs. */
async function finished(
  w: WriteStarted,
  reread: Reread,
  verdict: "new" | "old",
  r: Read,
  budgetMs: number,
): Promise<Settled> {
  if (verdict === "old") return { verdict: "old" };
  let landed = w.it.target;
  if (r.moved && r.moved !== "unreadable") {
    if (!isStopRequested()) await writeOrigin(w, reread, r.moved, budgetMs);
    landed = r.moved;
  }
  return { verdict: "new", landed };
}
