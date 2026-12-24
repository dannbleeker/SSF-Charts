/**
 * Settling a chart's tag after the fact: re-tagging, collection reads, and rescue.
 */
import { trace } from "../core/trace";
import { errorText } from "./office-error-text";
import { loadedValue } from "./office-proxy-read";
import { NOT_COMPLETE_NAME } from "../core/reconcile";
import { supports } from "./host-support";
import { ppRun } from "./host-run";
import { CHART_DRAW_TAG, CHART_ORIGIN_TAG, CHART_TAG, GROUP_NAME, isPlaceholderShape } from "./chart-tags";
import { newDrawNonce } from "./owner-tags";
import { boundedSync, isTimeout } from "./host-deadline";
import type { Scene } from "../core/scene";
import { sceneDrawnExtent, sceneInkOffset } from "../core/scene-diff";
import { proveSlide, type SlideProof } from "./slide-proof";

/**
 * Fresh-context group+tag rescue for a slide whose addAndRenderItem context died
 * with shapes on the slide but no group (a lateSettled render, or a retry whose
 * grouping sync was swallowed). The original context is dead by the time we
 * decide to rescue; open a new one, re-load the slide's shape collection,
 * addGroup them, and write the CHART_TAG so the chart is re-editable.
 *
 * Best-effort: returns false when the host lacks grouping (pre-1.8), addGroup
 * throws, the slide has fewer than 2 shapes, or any sync in the rescue path
 * rejects. Called AFTER the per-item status has been decided — never used to
 * turn a "failed" into a "rendered", only to lift a "rendered" that stayed
 * ungrouped into a re-editable one.
 */
/**
 * Whether the lone shape named `PowerChart` can be a chart that lost its config, and not somebody else's shape.
 *
 * A name is not proof, and two things the shape says about itself rule a candidate out. It already carries a config tag: it is a
 * chart's (this one's, or a copy's), and a write would replace that config with another chart's. Or it is not what a chart
 * without a config can be. That is one of:
 * - a group (native shapes), an image or a picture (picture mode), or a rectangle that took a picture fill;
 * - a text box or geometric shape with NO fill: `tagFirstShape` (ooxml.ts) names the lone text shape `PowerChart` for a chart with no
 *   data to draw (a pie, funnel, treemap or violin with no categories), which the host reads back as a text box, or as a geometric
 *   shape when it is a drawn frame, and neither is filled. A FILLED rectangle that holds no picture is a bystander, and so are a
 *   table, a line, a placeholder, and every other type.
 *
 * What makes the unfilled case safe is not the shape but the slide: this runs only from the repair pass, which has by now proved
 * the slide is the run's own (`proveSlide`: its slot tag and run, in this same run), that it holds exactly one `PowerChart`
 * shape (the caller), and that the shape has no config. A name alone would not be enough; the slide the name sits on is.
 * Anything the host would not answer is refused as well: the repair then reports the chart unidentified, which is true.
 */
async function mayBeRetagged(context: PowerPoint.RequestContext, target: PowerPoint.Shape): Promise<boolean> {
  const kind = String(loadedValue(() => (target as unknown as { type?: string }).type) ?? "").toLowerCase();
  if (!kind) return false;
  const existing = target.tags.getItemOrNullObject(CHART_TAG);
  existing.load("key");
  const geometric = kind.startsWith("geometric");
  // The host's name is `TextBox`; the offline test host calls it `text`.
  const textBox = kind === "textbox" || kind === "text";
  if (geometric || textBox) target.fill.load("type");
  await context.sync();
  // `true` is "no config here"; `false` is a config, and `undefined` is a host that would not say.
  if (loadedValue(() => existing.isNullObject) !== true) return false;
  if (kind === "group" || kind === "image" || kind === "picture") return true;
  if (!geometric && !textBox) return false;
  const fill = String(loadedValue(() => target.fill.type) ?? "").toLowerCase();
  return fill === "nofill" || (geometric && fill === "pictureandtexture");
}

/**
 * Write the config tag onto a slide's single SSF Charts object.
 *
 * The other half of `rescueGroupAndTag`, for the case where there is nothing
 * to group: a degraded picture, or a group whose tagging sync was dropped
 * while the shapes themselves committed. Both are ONE shape named
 * `PowerChart` carrying no `POWERCHART_CONFIG` — visibly a chart, and not
 * re-editable, with no repair that could reach them until this existed.
 *
 * Needs only PowerPointApi 1.3 (shape tags), not 1.8 — there is no grouping
 * here, so a host that cannot group can still have its charts made editable.
 *
 * `proof` is how the repair pass proves the slide at `slideIndex` is still the one it planned (`slide-proof.ts`), read in
 * THIS run before the write. It is REQUIRED: an optional guard is one a later caller can leave out without anything failing.
 */
export async function retagSlideChart(
  slideIndex: number,
  tagData: string | undefined,
  proof: SlideProof,
): Promise<boolean> {
  if (!supports("1.3") || !tagData) return false;
  try {
    return await ppRun(async (context) => {
      const shapes = await proveSlide(context, slideIndex, proof, "items/name,items/type");
      if (!shapes) return false;
      // The chart object, never the banner: tagging the NOT COMPLETE stripe
      // would make the stripe the editable "chart".
      // Exactly ONE shape named `PowerChart`, or nothing is written: a name is not proof of identity, and with two the first
      // is as likely another chart's as this one's. The repair reports the chart as refused (unidentified).
      const named = shapes.items.filter((sh) => (sh as unknown as { name?: string }).name === GROUP_NAME);
      if (named.length !== 1) return false;
      const target = named[0] as PowerPoint.Shape;
      if (!(await mayBeRetagged(context, target))) return false;
      // ONLY the config tag. The origin is deliberately not written here, and
      // takes no parameter, so it cannot be.
      //
      // It used to write `[caller.left, caller.top, shape.left, shape.top]`
      // using the repair's DEFAULT origin of (60, 90). That is not where the
      // chart was drawn — a generated deck centres its charts — so the pair
      // stopped agreeing and `origin + (live - anchor)` no longer resolved to
      // where the chart sits. On a real 38-slide run it rewrote 14 charts to
      // `[60, 90, 239.988, 120]` against a correct `[239.988, 120, 239.988,
      // 120]`, which would have teleported every one of them ~180pt left on
      // its first edit.
      //
      // A repair pass reads a settled deck; it cannot know where a chart was
      // originally drawn, so it must not claim to. Left absent or untouched,
      // an update falls back to the shape's own position — a slightly
      // different corner, not a different place on the slide.
      target.tags.add(CHART_TAG, tagData);
      try {
        await context.sync();
      } catch {
        return false;
      }
      return true;
    });
  } catch {
    return false;
  }
}

/**
 * Settle, then tag — the ordinary path's version of the repair pass's `retag`.
 *
 * `groupAndTagAll` writes the config tag inside the context that drew the
 * chart, through a shape proxy that is by then several syncs old. PowerPoint on
 * the web refuses those: `InvalidParam passed to GetItem(id)`, code 5010, at
 * `ShapeCollection.getItem` — 46 of them in one 38-item run, and the same
 * failure is what the self-test's `same scale across the deck` scenario reports
 * as "3 of 8 charts carry the shared scale; 3 still re-editable".
 *
 * The demo path already survives it, because `insertDemoDeck` re-reads the
 * settled deck afterwards and plans a `retag`. The ordinary insert and update
 * paths had no such pass, so on that host they simply shipped charts with no
 * config — visibly charts, and not re-editable, with nothing to recover them.
 * That is the whole of this function: give those two paths the recovery the
 * demo path has had all along.
 *
 * Not a retry of the write that just failed. The context that failed is gone;
 * this opens a new one and re-reads the slide, which is the same distinction
 * `groupAndTagAll`'s "no retry here on purpose" comment draws — a retry against
 * a host that just dropped a sync is what gave this project duplicate slides,
 * and a settled re-read is not one.
 *
 * The read-then-write shape is copied from `retagSlideChart` deliberately: a
 * shape handle from an `items` read, used in the batch after it, is the ONE
 * proxy pattern this host has been observed to honour — the repair pass landed
 * 23 retags that way in the same run that lost 46 tag writes.
 *
 * Best-effort, and silent about a chart it cannot identify: tagging the wrong
 * shape would make some other chart answer to this one's config.
 */
async function settleAndTagChart(
  slideId: string,
  tagData: string,
  run: SettleRun,
  shapeId?: string,
  box?: ChartBox,
): Promise<boolean | "blind"> {
  if (!supports("1.3") || !tagData) return false;
  // THE BINDING FIRST, because the two routes below are the ones this host has
  // been measured refusing: an id it will not give back, and a collection read
  // that lists shapes under ids that are not ours. A binding was taken from the
  // live proxy and needs neither.

  // With an id, try the cheap thing first — one batch, resolve and write, no
  // collection read at all.
  //
  // Not merely fewer round trips. A shape-collection read is the one thing on
  // this host that comes back SHORT without saying so (`hollowReads` models a
  // readback that asked about 19 shapes and was told 3), and a chart missing
  // from a short answer looks exactly like a chart that is gone. So the id path
  // stays first, and the collection read is what happens when it is refused.
  //
  // The whole chain is resolved inside the batch that uses it — slide, then
  // shape, then the write — because a handle resolved by an earlier sync is
  // what this host refuses (`shape-add-held-slide-proxy`: GeneralException).
  if (shapeId) {
    let refusal: unknown;
    try {
      const wrote = await ppRun(async (context) => {
        queueConfigTag(
          context.presentation.slides.getItemOrNullObject(slideId).shapes.getItemOrNullObject(shapeId),
          tagData,
          run,
        );
        // Named apart from the collection-read write below, and that is the
        // whole point of the wording. Both used to say "settling the chart's
        // config tag", so a refusal in the round log could be either — and
        // round 8 turned on exactly that: one chart's settle failed with the
        // shared label and nothing said whether the by-id write had been
        // refused, or whether it had been skipped for want of an id and the
        // collection read's write refused instead. Those are different bugs
        // wanting different fixes, and the two readings cost a forensic pass
        // over Office.js statement annotations that could not settle it either.
        await boundedSync(context, "settling the config tag by shape id");
        return true;
      });
      if (wrote) return true;
    } catch (err) {
      refusal = err;
      // Never answered is not refused: that write may have landed, whatever the writes after it say.
      if (isTimeout(err)) run.unanswered = true;
    }
    // Refused — and on the web that is the ordinary case, not the rare one.
    // Run 9 refused all five of them: `InvalidParam passed to GetItem(id)`,
    // code 5010, at `ShapeCollection.getItem`, on a slide and a shape both
    // resolved fresh inside a first sync of their own. That run's verdict was
    // "3 of 8 charts carry the shared scale ... the update reported
    // 5×no-config", which is those five refusals and nothing else.
    //
    // This used to give up here, on the grounds that "a collection search would
    // only find a DIFFERENT shape to put this chart's config on". That is true
    // with no id and false with one: the read below loads `items/id`, so the
    // caller's id picks its own shape out of the answer, and a chart that is
    // not in the answer is simply not tagged. The objection does not apply to
    // this branch, and falling through is the difference between a chart that
    // is re-editable and one that is not.
    //
    // Not a retry of the refused write, either — the same distinction the
    // header draws, and the reason the fallback runs in a context of its own.
    // The write above resolved the shape by id; the one below re-READS the
    // slide and writes through a member of that read, which is the one proxy
    // pattern this host has been observed to honour.
    trace("group", "the host refused a settle by id — re-reading the slide", {
      slideId,
      error: errorText(refusal),
    });
  }
  return settleByCollectionRead(slideId, tagData, run, shapeId, box);
}

/**
 * Is a shape the settle found only by NAME a candidate for this chart?
 *
 * NOTHING IS WRITTEN ONTO A NAME MATCH: identity is proven by shape id or draw nonce, never by name. So this decides only what the
 * settle may SAY about the group it found. Yes, and the candidate carries exactly the config being written (`ownConfig`): it is
 * this chart's own group, tagged while the host would not read its id back, and it is settled with no write. Yes without that
 * (no config tag, in the drawn box): it could be this chart and cannot be shown to be, so the chart is reported unidentified
 * ("blind", `unknown-shape`: click it and press Edit it). No: a different config (somebody else's chart), a box that is not the
 * draw's, or a host that would not say, and the chart is reported lost, unless the look was blind.
 *
 * Only a caller with NO id gets here: one that holds its chart's id and does not find it in the read has found a shape that is
 * not its chart, by the uniqueness of ids, and says so before asking. The box test (`boxMatchesFrame`) is geometry and a
 * backstop: a table beside the chart is also a group named `PowerChart` with no config, which is why a yes is never a write.
 *
 * Extracted because the end-to-end path resolves by id and never reaches the name branch, the same reason `chooseGroupMembers`
 * and `targetWithNoTagResult` are their own functions: the rule is what is worth checking.
 */
export function nameMatchIsACandidate(o: {
  hasConfig?: boolean;
  /** The candidate's config is exactly the one being written: this chart's own group, already tagged. */
  ownConfig?: boolean;
  /** True only when the candidate's box is where the chart was drawn; absent is refused. */
  frameMatches?: boolean;
}): boolean {
  // A different config is somebody else's (I1), and an unreadable one is refused.
  return o.frameMatches === true && (o.hasConfig === false || o.ownConfig === true);
}

/**
 * Where a chart was drawn, in slide points: the frame's corner and the scene's size.
 *
 * Two more things when the scene can say them, and each is absent when it cannot.
 *
 * `ink` is the box its GROUP takes, exactly: the group is the union of its parts, not the frame, and an
 * untitled clustered chart's starts about 42pt in. It needs `sceneDrawnExtent`, which abstains on any scene
 * with a node the host turns (a pie, a ring, a sunburst, a radar) AND on any with a diagonal line or a
 * polygon (stacked, line, combo, violin), so some of the most common kinds have none.
 *
 * `edge` is where that group's near corner is, which `sceneInkOffset` answers for every scene that draws
 * anything. For the kinds with no `ink` it is the one exact number there is: a combo under ~213pt wide
 * starts 10.65pt BEFORE its frame, and a pie's group starts up to 54pt AFTER it.
 */
export type ChartBox = {
  left: number;
  top: number;
  width: number;
  height: number;
  ink?: { left: number; top: number; width: number; height: number };
  edge?: { left: number; top: number };
};

/** The box a chart drawn at `frame` leaves on the slide: the frame and size, plus the ink box and near corner where the scene has them. */
export function drawnChartBox(frame: { left: number; top: number }, scene: Scene): ChartBox {
  const off = sceneInkOffset(scene);
  const ext = sceneDrawnExtent(scene);
  const box: ChartBox = { left: frame.left, top: frame.top, width: scene.width, height: scene.height };
  if (off) box.edge = { left: frame.left + off.x, top: frame.top + off.y };
  if (off && ext) box.ink = { left: frame.left + off.x, top: frame.top + off.y, width: ext.width, height: ext.height };
  return box;
}

type Rect = { left: number; top: number; width: number; height: number };

/** The corner within 3pt, each side within 15%: "this IS that box", where the two were measured equal to the hundredth. */
function isBox(box: Rect, want: Rect): boolean {
  const side = (a: number, b: number) => Math.abs(a - b) <= Math.max(3, b * 0.15);
  return (
    Math.abs(box.left - want.left) <= 3 &&
    Math.abs(box.top - want.top) <= 3 &&
    side(box.width, want.width) &&
    side(box.height, want.height)
  );
}

/**
 * The test for a chart whose group's box the scene cannot say: inside the frame, from where its ink begins,
 * not smaller than a fifth of it, and centred in it.
 *
 * Measured against every chart kind, titled and not, native and picture, in frames from 120x120 to 1000x300 and at
 * aspect ratios from 5:1 to 1:3, with the group the fake host makes: the group's near corner is never before `edge` by
 * more than 3.3pt in a frame of ordinary shape, but a stacked chart's CAGR line is a rotated shape whose unrotated box
 * hangs 13pt past the left of a 150pt-wide, 450pt-tall frame and 19pt past a 200x600 one (up to 9.6% of the width,
 * and 13% for a 120x120 scatter); its far side is never past the frame by more than 0.1pt, and its sides are at
 * least 32% of the frame's SHORT side. The floor is against the short side, not each side's own length: a pie is
 * height-limited, so in an 800x250 frame its 159x218 group is 19.9% of the width, and an untitled pie in 800x200 is
 * 16%, and a floor of a fifth of each side refused both. The slack is the larger of 5pt and 15% of a side; the floor
 * is 20% of the short side and the centring 30%, so none of those numbers is sized to the edge of what was seen.
 */
function insideTheFrame(box: Rect, frame: ChartBox): boolean {
  const near = frame.edge ?? frame;
  // A fifth of the frame's SHORT side, on both axes. A pie is height-limited, so in a wide short frame its group is a
  // fifth of the height and under a fifth of the width (159x218 in 800x250 is 19.9% of the width).
  const floor = Math.min(frame.width, frame.height) * 0.2;
  const axis = (at: number, size: number, from: number, start: number, extent: number) => {
    const slack = Math.max(5, extent * 0.15);
    return (
      at >= start - slack &&
      at + size <= from + extent + slack &&
      size >= floor &&
      Math.abs(at + size / 2 - (from + extent / 2)) <= extent * 0.3
    );
  };
  return (
    axis(box.left, box.width, frame.left, near.left, frame.width) &&
    axis(box.top, box.height, frame.top, near.top, frame.height)
  );
}

/**
 * Is this shape's box the chart that was just drawn at `frame`?
 *
 * A group's box is its INK, not its frame, so the frame's own corner is the wrong thing to
 * compare against: round 24 required the corner within 3pt of the frame and refused every
 * untitled, pie, donut, mekko, combo and waterfall chart's own group.
 *
 * A candidate is the chart when it is EITHER of two boxes. The frame's: a picture-mode chart
 * is one rectangle on exactly the frame, whatever its ink would have been (round 25 refused all
 * of them). Or the group's: with the scene's ink box (`frame.ink`) the corner within 3pt and each
 * side within 15%. Where the scene has no ink box (see `ChartBox`) it must instead pass
 * `insideTheFrame`, which uses the scene's near corner as its near bound. A host that gives no
 * number for a side matches nothing.
 *
 * It is a backstop, not proof: a bystander the size of the chart that sits where it was drawn
 * passes. So does a decoy carrying a COPY of the config being written (`ownConfig` compares text only): with
 * the id read-back refused, the tag write lost, and such a decoy in the box, the chart is reported settled while the real
 * redraw stays untagged. A residual, like the bystander drawn over the redrawn chart; no tag or geometry tells them apart. What keeps that rare is that this is only asked when the host has already refused both
 * the shape ids and the tag write, and no tag or id tells a table's group from a chart's.
 */
export function boxMatchesFrame(box: Partial<ChartBox>, frame: ChartBox): boolean {
  const num = (a: number | undefined): a is number => typeof a === "number" && Number.isFinite(a);
  if (!num(box.left) || !num(box.top) || !num(box.width) || !num(box.height)) return false;
  const rect = { left: box.left, top: box.top, width: box.width, height: box.height };
  if (isBox(rect, frame)) return true;
  return frame.ink ? isBox(rect, frame.ink) : insideTheFrame(rect, frame);
}

/**
 * Is this loose shape inside the frame the chart was drawn at? The test for an UNGROUPED chart's anchor.
 *
 * An ungrouped chart is its loose parts, and the config tag sits on the first of them (`created[0]`): a title, a
 * background, a bar. Its box is that part's, not the chart's, so `boxMatchesFrame` (which asks for the chart's own
 * extent) refuses it. All that can be asked of a part is that it lies inside the frame, with the slack `insideTheFrame`
 * allows (a combo's first part starts 10.65pt before its frame, a rotated line hangs past the side). No size floor, no
 * centring: a title is a sliver. The geometry only narrows what has its config value read; the value must still equal
 * the one being written, which is what takes a shape.
 */
export function insideDrawnFrame(box: Partial<ChartBox>, frame: ChartBox): boolean {
  const num = (a: number | undefined): a is number => typeof a === "number" && Number.isFinite(a);
  if (!num(box.left) || !num(box.top) || !num(box.width) || !num(box.height)) return false;
  const axis = (at: number, size: number, from: number, extent: number) => {
    const slack = Math.max(5, extent * 0.15);
    return size >= 0 && at >= from - slack && at + size <= from + extent + slack;
  };
  return axis(box.left, box.width, frame.left, frame.width) && axis(box.top, box.height, frame.top, frame.height);
}

/** What the settle reads off a chart it found by NAME: whether it holds a config, whether that is the one being written, and whether its box is the draw's. */
async function readNameCandidate(
  context: PowerPoint.RequestContext,
  target: PowerPoint.Shape,
  tagData: string,
  box: ChartBox,
  slideId: string,
  run: SettleRun,
): Promise<{ hasConfig?: boolean; ownConfig?: boolean; frameMatches?: boolean; unread?: true }> {
  const existing = target.tags.getItemOrNullObject(CHART_TAG);
  // Whether it holds a config (the key), never the value yet: the value is read only for a candidate in the box, and through the run.
  existing.load("key");
  target.load("left,top,width,height");
  try {
    await boundedSync(context, "checking the chart found by name is not already someone else's");
    const hasConfig = !loadedValue(() => existing.isNullObject);
    const got = (k: "left" | "top" | "width" | "height") => loadedValue(() => (target as unknown as ChartBox)[k]);
    const frameMatches = boxMatchesFrame(
      { left: got("left"), top: got("top"), width: got("width"), height: got("height") },
      box,
    );
    const ownConfig =
      hasConfig && frameMatches
        ? await holdsOwnValue(context, run, slideId, tagData, [{ shape: target, tag: existing }])
        : false;
    // A box the host would not give (a group answering where it is and not how big) is a look that saw nothing.
    const unread = (["left", "top", "width", "height"] as const).some((k) => typeof got(k) !== "number");
    return { hasConfig, ownConfig, frameMatches, ...(unread ? { unread: true as const } : {}) };
  } catch (err) {
    trace("group", "could not read the name-matched chart's tags", { slideId, error: errorText(err) });
    return { unread: true };
  }
}

/**
 * What one settle run (`settleUntaggedCharts`) may ask the host to read as config VALUES, across every pending chart and every slide: a
 * value can be 32 MiB (`MAX_CONFIG_TAG_BYTES`) and a decoy a hostile deck plants is read for free by the next chart unless the run
 * remembers it. A value that matches must equal some pending chart's config, so what is
 * looked for sets what may be read: the budget is twice the pending configs' total length (a grid of 4096 x 256 holds several MB, and
 * its own config is what is being settled) plus `RUN_VALUE_BASE`, so decoys cost at most in proportion to the legitimate data. Without
 * that, a fixed budget reported a big chart lost. Hostile: 12 pending charts over four 32 MiB decoys asked for 1.5 GB. A value's size is not known until it is read, so
 * none is refused for its size: loading stops once what was read has used the budget up. The batches start at one value and grow to
 * `MAX_VALUE_BATCH`, so the first costs at most one value and no single sync asks for more than four (4 x 32 MiB), whatever came before it.
 */
const RUN_VALUE_BASE = 512 * 1024;
/** Value loads per run before any chart is counted: the bound on a slide of tiny decoys, where the characters never run out. */
const MAX_VALUE_LOADS = 32;
/**
 * Value loads each pending chart adds to that: every chart that already holds its own config needs one load to be recognised, so a
 * flat 32 reported the 33rd of 40 charts (each on its own slide) lost, "no longer editable", over a fine chart. The characters scale
 * with the pending configs for the same reason; a decoy costs the small per-chart allowance, never more.
 */
const VALUE_LOADS_PER_CHART = 4;
/** Values asked for in one sync, at most: the worst a hostile slide can make one sync cost is this many 32 MiB tags. */
const MAX_VALUE_BATCH = 4;

/** One settle run's memory: each config value already read (keyed by slide and shape id) and what is left to spend on more. */
export type SettleRun = {
  values: Map<string, string>;
  charsLeft: number;
  loadsLeft: number;
  /** The draw nonce the config write in flight carries (`queueConfigTag`): meaningful only once that write has landed. */
  nonce?: string;
  /** A write of this chart's config was sent and its sync timed out: the host never answered, so it may have landed. */
  unanswered?: boolean;
};

/**
 * Queue a settled chart's config tag and, in the SAME sync (no round trip), a fresh draw nonce on the same shape. A chart the
 * settle repairs is as much an anchor as one the drawing context tagged, and a target with no nonce can only be proven by the
 * config tag's presence: left bare, an id another chart later takes would pass for it (`anchor-proof.ts`). The nonce is the run's
 * to hand back (`run.nonce`) once the write landed. A nonce add the host will not queue leaves the config alone, as before.
 */
function queueConfigTag(shape: PowerPoint.Shape, tagData: string, run: SettleRun): void {
  run.nonce = undefined;
  shape.tags.add(CHART_TAG, tagData);
  const nonce = newDrawNonce();
  if (!nonce) return;
  try {
    shape.tags.add(CHART_DRAW_TAG, nonce);
    run.nonce = nonce;
  } catch {
    // The config is queued and stands alone.
  }
}

function newSettleRun(pending: { tagData: string }[]): SettleRun {
  const wanted = pending.reduce((sum, p) => sum + p.tagData.length, 0);
  return {
    values: new Map(),
    charsLeft: RUN_VALUE_BASE + 2 * wanted,
    loadsLeft: MAX_VALUE_LOADS + VALUE_LOADS_PER_CHART * pending.length,
  };
}

/**
 * Does any of these shapes hold exactly `tagData` as its config? Each value is read ONCE per run: a shape whose value an earlier pending
 * chart already read is compared from memory, whatever box this chart was drawn in. The reads that are left go in batches of 1, 2, 4, 4 ...
 * (one sync each, never one per shape), and stop at the first match, when the run has spent its characters or
 * its loads, or when there is nothing left to read. A value that was not read is not a match: the chart is then reported lost, which is true.
 */
async function holdsOwnValue(
  context: PowerPoint.RequestContext,
  run: SettleRun,
  slideId: string,
  tagData: string,
  held: { shape: PowerPoint.Shape; tag: PowerPoint.Tag }[],
): Promise<boolean> {
  const keys = held.map((h) => {
    const id = loadedValue(() => (h.shape as unknown as { id?: string }).id);
    return typeof id === "string" ? `${slideId}\u0000${id}` : undefined;
  });
  const known = (i: number) => (keys[i] === undefined ? undefined : run.values.get(keys[i]));
  if (held.some((_, i) => known(i) === tagData)) return true;
  let todo = held.map((_, i) => i).filter((i) => known(i) === undefined);
  for (
    let batch = 1;
    todo.length && run.loadsLeft > 0 && run.charsLeft > 0;
    batch = Math.min(batch * 2, MAX_VALUE_BATCH)
  ) {
    const take = todo.slice(0, Math.min(batch, run.loadsLeft));
    todo = todo.slice(take.length);
    run.loadsLeft -= take.length;
    for (const i of take) held[i].tag.load("value");
    // ONE call site for both looks, so the tripwire on the settle path's bounded syncs (office-render) counts it once.
    await boundedSync(context, "reading the config values of the charts found by name");
    for (const i of take) {
      const value = loadedValue(() => held[i].tag.value);
      if (typeof value !== "string") continue;
      run.charsLeft -= value.length;
      const key = keys[i];
      if (key !== undefined) run.values.set(key, value);
      if (value === tagData) return true;
    }
  }
  if (todo.length)
    trace("group", "this run's budget for reading config values is spent", { slideId, unread: todo.length });
  return false;
}
/**
 * Both looks (among the groups named `PowerChart`, and among the loose shapes, where an ungrouped chart is dozens) measure every shape
 * they are given, up to this many: more than this and the slide is something else and the look does not run. The cost of a measure is the
 * four numbers and the key of each shape, a few bytes; what can be large, the config value, is capped separately and per run.
 * The named look was capped at 24 and reported a chart lost on a slide of 25 charts that held its config.
 */
const MAX_SHAPES_TO_MEASURE = 400;

/**
 * With several groups named `PowerChart` on the slide and no id, the settle cannot choose one to WRITE onto. It can still see that
 * one of them already carries exactly this config in the box this chart was drawn at: that is the chart, tagged, and nothing is lost.
 * Another chart redrawn in the same run is the usual neighbour, and its group holds ITS config, not this one.
 *
 * Two syncs whatever the number of charts, never one per chart. The first loads the four numbers of every shape and whether it holds a
 * config at all (the tag's key, a few bytes each); the box test and "holds one" discard the neighbours and the bare shapes. The second
 * loads the config VALUE, which can be 32 MiB, of those left, through the run (`holdsOwnValue`: once per shape for the whole run, and capped): asking presence first is what lets an ungrouped
 * chart's anchor be found among dozens of loose parts, where reading the first four in the box would read the wrong ones. This used to read each group's value before its geometry, one sync apiece: 12 charts on a slide cost 78
 * syncs, and 400 groups named `PowerChart` 402 syncs and 1.68 GB asked for. Above `MAX_SHAPES_TO_MEASURE` it does not look.
 */
async function anyHoldsOwnConfig(
  context: PowerPoint.RequestContext,
  named: PowerPoint.Shape[],
  tagData: string,
  box: ChartBox,
  slideId: string,
  run: SettleRun,
  fits: (rect: Partial<ChartBox>, frame: ChartBox) => boolean = boxMatchesFrame,
  most = MAX_SHAPES_TO_MEASURE,
): Promise<boolean | "blind"> {
  if (named.length > most) {
    trace("group", "too many shapes to look for this chart's config on", { slideId, shapes: named.length });
    return false;
  }
  try {
    // Geometry and WHETHER each shape holds a config (`key`, a few bytes), never its value, in the one sync.
    const held = named.map((sh) => sh.tags.getItemOrNullObject(CHART_TAG));
    named.forEach((sh, i) => {
      sh.load("left,top,width,height");
      held[i].load("key");
    });
    await boundedSync(context, "measuring the charts found by name");
    const got = (sh: PowerPoint.Shape, k: "left" | "top" | "width" | "height") =>
      loadedValue(() => (sh as unknown as ChartBox)[k]);
    const candidates = named
      .map((shape, i) => ({ shape, tag: held[i] }))
      .filter(
        ({ shape, tag }) =>
          !loadedValue(() => tag.isNullObject) &&
          fits(
            {
              left: got(shape, "left"),
              top: got(shape, "top"),
              width: got(shape, "width"),
              height: got(shape, "height"),
            },
            box,
          ),
      );
    if (!candidates.length) return false;
    const own = await holdsOwnValue(context, run, slideId, tagData, candidates);
    if (own) trace("group", "one of several charts found by name already carries this chart's config", { slideId });
    return own;
  } catch (err) {
    // A read the host refused saw nothing, which is not the same as seeing the chart is not there.
    trace("group", "could not read the charts found by name", { slideId, error: errorText(err) });
    return "blind";
  }
}

/** Whether the host gave this shape's box (all four numbers), which every look that measures a shape needs to place it. */
function hasBox(sh: PowerPoint.Shape): boolean {
  return (["left", "top", "width", "height"] as const).every(
    (k) => typeof loadedValue(() => (sh as unknown as ChartBox)[k]) === "number",
  );
}

/**
 * The settle's one look at the slide: its shapes, and whether that look could have SEEN the chart.
 *
 * "Found nothing" is only a finding when the listing was whole. It is empty (the slide read came back with no shape), short (the
 * slide's own count, queued in the same sync, says more shapes than were listed), or hollow (a shape answered with no name) when the
 * host could not show the slide, and a chart missing from such a listing says nothing about its config. `blind` is that, and a settle
 * that finds nothing on a blind look must not report the config unsaved: the grouped chart's tag had landed in the case that found this.
 * No sync of its own: the count rides the listing's, as the deck scan's does, and a host with no `getCount` costs the corroboration only.
 */
async function listSlideToSettle(
  context: PowerPoint.RequestContext,
  slideId: string,
  shapeId: string | undefined,
): Promise<{ items: PowerPoint.Shape[]; blind: boolean }> {
  let shapes: PowerPoint.ShapeCollection;
  let count: { value: number } | undefined;
  try {
    shapes = context.presentation.slides.getItemOrNullObject(slideId).shapes;
    // `items/type` so a placeholder can be told from a bar BEFORE any tag is read: the looks below queue a tag read
    // on every shape they measure, and one addressed to a date or footer placeholder rejects the whole sync on the web.
    shapes.load("items/id,items/name,items/type");
    try {
      count = shapes.getCount();
    } catch {
      count = undefined;
    }
    await boundedSync(context, "re-reading a slide to tag the chart it would not tag");
  } catch (err) {
    // The host would not take the look at all (the load threw, or the sync carrying it was rejected): nothing was seen, so
    // nothing is known about the config, and writing nothing is the whole of what this look did. It is blind, never "lost".
    trace("group", "the settle's re-read was refused", { slideId, error: errorText(err) });
    return { items: [], blind: true };
  }
  let listed: PowerPoint.Shape[];
  try {
    listed = shapes.items;
  } catch (err) {
    trace("group", "the settle's re-read would not answer", { slideId, error: errorText(err) });
    return { items: [], blind: true };
  }
  // Never a placeholder (`isPlaceholderShape`): this add-in tags only shapes it drew, so none is the chart or its anchor.
  const items = (listed ?? []).filter((sh) => !isPlaceholderShape(sh));
  // Say it. This was a bare `return false`, and reconstructing what the settle had actually done on a real host then took a
  // forensic pass over the statement shapes in a run log, because a settle that never ran, one that ran and found nothing, and one that
  // ran and was refused all end at `settled=0 lost=1`. Four of five settles in one round ended HERE, on the empty collection read.
  if (!items.length) {
    trace("group", "the settle's re-read came back empty", { slideId, askedById: Boolean(shapeId) });
    return { items, blind: true };
  }
  const total = loadedValue(() => count?.value);
  const short = typeof total === "number" && total > (listed ?? []).length;
  const hollow = items.some((sh) => typeof loadedValue(() => (sh as unknown as { name?: string }).name) !== "string");
  if (short || hollow)
    trace("group", "the settle's re-read was not whole", { slideId, listed: listed.length, total, hollow });
  return { items, blind: short || hollow };
}

/**
 * Find the chart by re-reading the slide's shapes, and tag the one the caller's id names.
 *
 * With a `shapeId` this is exact: the read loads `items/id` and the caller's id picks its own shape out, and that is the only
 * shape written onto. Without one a group found by name is never written onto (see `nameMatchIsACandidate`): it settles the
 * chart only when it already carries exactly this chart's config, and otherwise the chart is reported unidentified or lost.
 */
async function settleByCollectionRead(
  slideId: string,
  tagData: string,
  run: SettleRun,
  shapeId?: string,
  box?: ChartBox,
): Promise<boolean | "blind"> {
  // A by-id write that was refused left a nonce of its own: this read starts clean, so a chart it settles without a write has none.
  run.nonce = undefined;
  // Set the moment this run starts to WRITE. A throw before it is a look that did not see ("blind"); one after it is a write the
  // host refused, and the config is not there ("false"): the two must not share an answer.
  let writing = false;
  try {
    return await ppRun(async (context) => {
      const { items, blind } = await listSlideToSettle(context, slideId, shapeId);
      // Nothing listed is no sight of the slide at all (and was traced as such).
      if (!items.length) return "blind";
      /** The answer when nothing was settled: "blind" when the look above could not have seen the chart, so nothing here says its config is missing. */
      const unsettled: false | "blind" = blind ? "blind" : false;
      // By id where there is one. An ungrouped chart's anchor is a plain shape with an
      // ordinary name, so the name search below cannot see it at all; a caller with no id
      // finds it only by the config it already carries (`ownLoose`, never written onto).
      const byId = shapeId
        ? items.find((sh) => loadedValue(() => (sh as unknown as { id?: string }).id) === shapeId)
        : undefined;
      // Only ever a GROUP or a degraded picture — see above for why the name
      // search cannot reach anything else.
      const named = items.filter((sh) => loadedValue(() => (sh as unknown as { name?: string }).name) === GROUP_NAME);
      const target = byId ?? (named.length === 1 ? named[0] : undefined);
      // An ungrouped chart's anchor is a loose shape with an ordinary name, so after the name search comes this look.
      const ownLoose = async () =>
        !shapeId && box
          ? anyHoldsOwnConfig(
              context,
              items.filter((sh) => !named.includes(sh)),
              tagData,
              box,
              slideId,
              run,
              insideDrawnFrame,
            )
          : false;
      const severalHold =
        !target && !shapeId && box && named.length > 1
          ? await anyHoldsOwnConfig(context, named, tagData, box, slideId, run)
          : false;
      if (severalHold === true) return true;
      if (!target) {
        const loose = await ownLoose();
        if (loose === true) return true;
        // The looks above measured every shape listed; one whose box the host would not give was not looked at.
        // A look that was refused (`"blind"`) saw nothing either.
        const unmeasured =
          (!shapeId && !!box && items.some((sh) => !hasBox(sh))) || severalHold === "blind" || loose === "blind";
        trace("group", "no single untagged chart to settle a tag onto", {
          slideId,
          named: named.length,
          askedById: Boolean(shapeId),
          blind,
          unmeasured,
        });
        return unmeasured ? "blind" : unsettled;
      }
      // A chart found BY NAME is not provably ours, and the header above only
      // guarded half of that.
      //
      // "Exactly one thing that calls itself a chart" stops the guess when there
      // are several. It does not stop the guess when the one on the slide is
      // somebody else's: our chart is ungrouped — which is WHY it has no
      // shapeId, and why the name search cannot see it — while the group that
      // is there belongs to a chart whose own config landed perfectly well. The
      // settle then wrote our config over theirs and reported a repair, so
      // the user opens that chart and gets a different one's data.
      //
      // A shape that already carries a config is by definition not the shape
      // that lost one — unless the config is exactly the one this settle is
      // writing (`ownConfig`), in which case it IS this chart's group, tagged,
      // and is settled with no write. Asked only on the name branch, and only after a
      // candidate exists, so the by-id path — the one that carries real charts
      // — pays nothing.
      if (!byId) {
        // Before the tag read: with an id held, the answer cannot change.
        if (shapeId) {
          trace("group", "the chart's id is not in the read, so the one found by name is not it", {
            slideId,
            shapeId,
            blind,
          });
          return unsettled;
        }
        // No id and no frame: nothing here could tell our chart from a bystander's.
        if (!box) {
          trace("group", "no shape id and no frame to match a chart found by name against", { slideId });
          return false;
        }
        const { unread, ...read } = await readNameCandidate(context, target, tagData, box, slideId, run);
        if (!nameMatchIsACandidate(read)) {
          trace("group", "the chart found by name is not a candidate for this chart", { slideId, ...read, unread });
          // A candidate whose box or tags would not be read is not shown to be someone else's.
          return (await ownLoose()) || (blind || unread ? "blind" : false);
        }
        // Already carries exactly the config this settle is writing, in the box it was drawn at: its own
        // group, whose tag landed while the host would not read its id back. Nothing to write; it is settled.
        if (read.ownConfig) {
          trace("group", "the chart found by name already carries this chart's config", { slideId });
          return true;
        }
        // IDENTITY IS PROVEN BY ID OR BY DRAW NONCE, NEVER BY NAME. PowerPoint does not keep `PowerChart` unique: another chart's
        // group (an overlapping chart whose own config write was refused, or one redrawn in this batch) is named the same and
        // can sit in this frame, and three rounds of writes onto the wrong chart came of trusting that it is this one. A group
        // found only by name is not written onto however well it fits; the chart is reported unidentified ("blind", the
        // `unknown-shape` note: click it and press Edit it).
        trace("group", "the chart found by name is not shown to be ours, so no config is written onto it", { slideId });
        return (await ownLoose()) || "blind";
      }
      // Only the config tag. The origin pair is deliberately not rewritten
      // here, for the reason `retagSlideChart` spells out: this context cannot
      // know where the chart was originally drawn, and a wrong origin
      // teleports the chart on its first edit.
      writing = true;
      queueConfigTag(target, tagData, run);
      // See the by-id write's label: these two must not share a name.
      await boundedSync(context, "settling the config tag on a shape found by id");
      return true;
    });
  } catch (err) {
    // Refused after the write was queued: the config is not on the slide. Refused before: nothing was looked at, which says
    // nothing about the config (the look's own throws are caught in `listSlideToSettle`; this is what is left, a run the host
    // would not start or a read it threw from).
    //
    // A write the host never ANSWERED is neither: its sync timed out, and a timed-out write may have landed
    // (`withTimeoutOrVerify`, office-js#1650). Nothing says the config is missing, so the chart is "blind" (unknown-shape:
    // click it and press Edit it), never "false" ("no longer editable").
    const silent = writing && isTimeout(err);
    if (silent) run.unanswered = true;
    trace(
      "group",
      silent
        ? "the settle's write was not answered, so it may have landed"
        : writing
          ? "the settle's write was refused"
          : "the settle could not look",
      { slideId, error: errorText(err) },
    );
    return writing && !silent ? false : "blind";
  }
}

/**
 * Tag every chart whose config did not land, once the drawing context is gone.
 *
 * Traced as a group rather than per chart: on a host that refuses the whole
 * batch this runs once per chart in the run, and one line each would bury the
 * run log it shares with the drawing.
 *
 * Answers the keys it SETTLED. `blind`, when given, is filled with the keys it did not settle because its own look at the slide
 * could not have seen the chart (see `listSlideToSettle`): those are not shown to be unsaved, and the caller must not say they are.
 */
export async function settleUntaggedCharts(
  pending: {
    key: string;
    slideId: string;
    tagData: string;
    shapeId?: string;
    box?: ChartBox;
  }[],
  blind: Set<string> = new Set(),
  nonces: Map<string, string> = new Map(),
  unanswered: Set<string> = new Set(),
): Promise<Set<string>> {
  const settled = new Set<string>();
  if (!pending.length) return settled;
  // Keyed by the CALLER's own key, not by `shapeId`. A chart whose new shapes
  // could not be read back has no shape id to be keyed by — `shapeId` is
  // legitimately undefined there — and keying on it collapsed every such chart
  // into one bucket, so one settle landing would have cleared the `lost` marker
  // off all of them.
  // One run, one memory of the config values read: see `holdsOwnValue`.
  const run = newSettleRun(pending);
  for (const p of pending) {
    run.nonce = undefined;
    run.unanswered = false;
    const done = await settleAndTagChart(p.slideId, p.tagData, run, p.shapeId, p.box);
    // A write the host never answered may have landed, so nothing after it can say the config is missing: the chart is "blind"
    // however the later look or write ended, and `unanswered` says why (the drawing context's refusal no longer proves it absent).
    if (done !== true && run.unanswered) {
      blind.add(p.key);
      unanswered.add(p.key);
    } else if (done === true) {
      settled.add(p.key);
      // The nonce the settled write carried, for the chart's target: only a write that landed names one.
      if (run.nonce) nonces.set(p.key, run.nonce);
    } else if (done === "blind") blind.add(p.key);
  }
  // Say which of the three happened, in the MESSAGE. It used to be one
  // sentence — "settled the config tag the drawing context could not write" —
  // with the numbers underneath, and the 2026-08-08 round printed it five times
  // carrying `settled: 0, lost: 1` every time. Anyone scanning messages, which
  // is how a 190-entry run log is read, saw five repairs that never happened.
  // A message that names an outcome has to be the outcome.
  //
  // All three share the `settle pass:` prefix, and that is load-bearing rather
  // than tidy. The absence of this trace is itself a diagnosis — it is
  // unconditional whenever `settleUntaggedCharts` is handed anything, so a run
  // with `tagging failed` events and no line here proves the pass was never
  // INVOKED, which is a different bug from a pass that ran and failed. That
  // reading only survives if one search still finds every form.
  const lost = pending.length - settled.size;
  trace(
    "group",
    settled.size === 0
      ? "settle pass: could not repair any config tag the drawing context lost"
      : lost === 0
        ? "settle pass: repaired every config tag the drawing context lost"
        : "settle pass: repaired SOME of the config tags the drawing context lost",
    // `withId` is what separates the settle's two routes, and the round of
    // 2026-08-11 shows why the summary needs it. Four charts in that scenario
    // hit `the settle's re-read came back empty` and were lost; a fifth was
    // repaired — and the call that repaired it was `settling the config tag on
    // a shape found by NAME`, not by id. So the discriminator there was not
    // whether the chart had been grouped (it had): it was whether the settle's
    // own fresh-context collection read answered at all. Reading that out took
    // a hand pass over `afterAnswering` strings; the count says it directly.
    {
      charts: pending.length,
      settled: settled.size,
      lost,
      withId: pending.filter((p) => p.shapeId).length,
      ...(blind.size ? { blind: blind.size } : {}),
    },
  );
  return settled;
}

/**
 * HARNESS / DEMO ONLY. Groups and tags the slide's loose shapes by SLIDE INDEX with no proof that they are this chart's
 * (no anchor id, no draw nonce, no ownership check): on a deck a co-author is editing it would group and tag their shapes
 * as ours. It is reachable only through `reconcileDeck` / `applyReconcilePlan` (deck-reconcile.ts), which `demo-deck.ts`
 * and `harness-ui.ts` drive on a deck the harness built itself. Never call it from a user-facing path (insert, update,
 * Explode, Same Scale, the pane); `test/rescue-group-and-tag-is-harness-only.test.ts` fails if another module imports it.
 * It takes the `proof` the slide at `slideIndex` is the planned one (`slide-proof.ts`), required, and checks it in the write's own run.
 */
export async function rescueGroupAndTag(
  slideIndex: number,
  tagData: string | undefined,
  origin: { left: number; top: number },
  proof: SlideProof,
): Promise<boolean> {
  if (!supports("1.8")) return false;
  try {
    return await ppRun(async (context) => {
      // The slide at this index is proved to be the planned one in THIS run, before anything is grouped: see `slide-proof.ts`.
      // The proof is a REQUIRED parameter: an optional guard is one a later caller can leave out without anything failing.
      const proven = await proveSlide(context, slideIndex, proof, "items/name");
      if (!proven) return false;
      const shapes = proven as unknown as PowerPoint.ShapeCollection & {
        items: PowerPoint.Shape[];
        addGroup(items: PowerPoint.Shape[]): PowerPoint.Shape;
      };
      // Never group the banner in with the chart. Once inside, it is invisible
      // to every later repair (a snapshot reads top-level names) and it rides
      // along with the chart forever. A real run shipped a Line chart whose
      // group held 37 shapes — 36 of them the chart, one a NOT COMPLETE stripe.
      const items = shapes.items.filter((s) => (s as unknown as { name?: string }).name !== NOT_COMPLETE_NAME);
      if (items.length < 2) return false;
      let group: PowerPoint.Shape;
      try {
        group = shapes.addGroup(items);
      } catch {
        trace("group", "the host refused addGroup", { slideIndex, shapes: items.length });
        return false;
      }
      group.name = GROUP_NAME;
      const canTag = supports("1.3") && !!tagData;
      if (canTag) {
        group.tags.add(CHART_TAG, tagData);
        // load left/top to write the CHART_ORIGIN_TAG below.
        group.load("id,left,top");
      }
      try {
        await context.sync();
      } catch {
        // Group did not commit (host refused the addGroup) — leave the slide
        // with its loose shapes. Caller's `grouped` stays false.
        return false;
      }
      if (canTag) {
        group.tags.add(CHART_ORIGIN_TAG, JSON.stringify([origin.left, origin.top, group.left, group.top]));
        try {
          await context.sync();
        } catch {
          /* origin tag didn't land — chart is grouped and re-editable, drag
           * behavior degrades gracefully to updating without an anchor. */
        }
      }
      return true;
    });
  } catch {
    return false;
  }
}
