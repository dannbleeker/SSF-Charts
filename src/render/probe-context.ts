/**
 * The scratch slide and timing rounds the host probes run on.
 */
import { loadedValue, queueNullCheck } from "./office-proxy-read";
import { errorText } from "./office-error-text";
import { trace } from "../core/trace";
import { boundedRun } from "./host-deadline";
import { namedShape } from "./named-shape";
import { READBACK_TIMEOUT_MS } from "./host-timing";
import { isStopRequested } from "./run-stop";

/** What a host probe is handed: a live context, and a slide it may wreck. */
export interface ProbeContext {
  /** The deck's slide collection, for questions about lookup and counting. */
  slides: PowerPoint.SlideCollection;
  /**
   * The presentation itself, for the few questions that are not about slides.
   *
   * Handed over explicitly rather than reached for through `slides.context`: that property is part of the real proxy contract and
   * the fake does not model it, so a probe that used it would answer `unreadable` in CI.
   */
  presentation: PowerPoint.Presentation;
  /**
   * The scratch slide, RE-ACQUIRED on every call, never a proxy to hold.
   *
   * A handle on a freshly added slide is only good inside the sync that acquired it. Measured on PowerPoint for the web: probes that
   * wrote through a held proxy failed (`GeneralException` on the shape add, or a sync that never came back) while probes that
   * read through a proxy of their own were answered.
   */
  scratch: () => PowerPoint.Slide;
  scratchId: string;
  /**
   * A slide that was in the deck BEFORE this run: the control for every question about freshness.
   *
   * Undefined on a deck the run has entirely built; a probe that needs it reports that it had none. Nothing may WRITE to it: it is
   * someone's own presentation.
   */
  durableSlideId?: string;
  /**
   * A shape this host has already agreed to name, from a chart the self-test drew and tagged (see `namedShape`). Undefined before
   * any chart exists: the first probe pass of a round runs before the battery has drawn anything.
   */
  namedShape?: { slideId: string; shapeId: string };
  sync: () => Promise<void>;
}

/**
 * Thrown when a probe never got as far as its question, with WHICH of two ways that happened:
 *
 * - `gone`: the host says the slide is not there. Something took it away, or it never durably existed under that id.
 * - `silent`: the host will not say either way. `isLive` reads `isNullObject`, which `queueNullCheck` populates by loading a REAL
 *   property, so this is also the symptom of that trick not working on this host.
 *
 * One word separates "the diagnostic littered the deck" from "the add-in's central existence check is broken here".
 */
export class ScratchSlideUnavailable extends Error {
  constructor(readonly why: "gone" | "silent") {
    super(
      why === "gone"
        ? "the host says the scratch slide is gone"
        : "the host would not say whether the scratch slide exists",
    );
    this.name = "ScratchSlideUnavailable";
  }
}

/**
 * Run one host probe against a scratch slide, bounded.
 *
 * Its own context per probe, deliberately: a question about proxy staleness or a wedged sync must not carry its damage into the
 * next question. Bounded for the same reason: one silent question costs a budget, not the run.
 */
export async function withProbeContext<T>(
  scratchId: string,
  budgetMs: number,
  fn: (ctx: ProbeContext) => Promise<T>,
  durableSlideId?: string,
  /**
   * Skip the liveness check for a question that never touches the slide.
   *
   * The check is the likeliest thing to fail on this host (a fresh slide's id resolves once and then can stop), so charging it to a
   * question that does not need a slide would turn a real answer into `no-scratch-slide`.
   */
  slideless = false,
): Promise<T> {
  return boundedRun(
    "asking the host a probe question",
    async (context) => {
      if (!slideless) {
        const scratch = context.presentation.slides.getItemOrNullObject(scratchId);
        queueNullCheck(scratch);
        await context.sync();
        const flag = loadedValue(() => scratch.isNullObject);
        if (flag !== false) throw new ScratchSlideUnavailable(flag === true ? "gone" : "silent");
      }
      // One handle per sync-batch, never the `scratch` proxy the liveness check above holds: that one is a sync old by now. Per BATCH
      // rather than per call, as a handle is good inside the sync that acquired it and per call would spend more host lookups.
      let handle: PowerPoint.Slide | null = null;
      return fn({
        slides: context.presentation.slides,
        presentation: context.presentation,
        scratch: () => (handle ??= context.presentation.slides.getItemOrNullObject(scratchId)),
        scratchId,
        durableSlideId,
        // Read at context-build time, so a later probe pass sees a chart the earlier scenarios drew.
        namedShape: namedShape() ?? undefined,
        sync: async () => {
          await context.sync();
          handle = null;
        },
      });
    },
    budgetMs,
  );
}

/** One round of shape adds, and what it cost. */
export interface ShapeRound {
  /** 1-based, in the order the rounds were issued. */
  round: number;
  /** Wall-clock for this round's adds plus the sync that committed them. */
  ms: number;
  /** How many shapes the round queued. Constant by construction — carried so a reader need not assume. */
  shapes: number;
}

/** What a timed series came back with, and why it stopped if it stopped early. */
export interface ShapeRoundSeries {
  rounds: ShapeRound[];
  /** Set when fewer rounds came back than were asked for. */
  cutShort?: string;
}

/**
 * The measurement grid `timeShapeRounds` lays its rectangles out on, exported so a caller that hands it an origin can check the
 * footprint fits.
 */
export const GRID_COLS = 12;
export const GRID_PITCH = 10;
export const GRID_CELL = 8;

/** How much room `n` shapes need at this pitch. */
export function gridFootprint(n: number): { width: number; height: number } {
  const cols = Math.min(n, GRID_COLS);
  const rows = Math.ceil(n / GRID_COLS);
  return {
    width: Math.max(0, (cols - 1) * GRID_PITCH + GRID_CELL),
    height: Math.max(0, (rows - 1) * GRID_PITCH + GRID_CELL),
  };
}

/**
 * Add shapes to one slide in N timed rounds, either all inside ONE request context or one context per round.
 *
 * It separates three causes of a long run slowing down and wedging (a context accumulating proxies, the deck growing, the tab
 * ageing) by differing the arms in exactly one thing, how long a context lives. Compare each series' own SLOPE, not the two levels:
 * whichever arm runs second faces a bigger deck and an older tab.
 *
 * Deliberately plain rectangles rather than charts, with no fills, groups or tags to make the arms differ in anything else. Each
 * shape is named, in both arms equally, so the deck the experiment leaves behind can be read afterwards.
 *
 * Partial results are the point: a series that wedges at round five returns the four rounds it has and says so.
 */
export async function timeShapeRounds(
  slideId: string,
  opts: {
    rounds: number;
    perRound: number;
    oneContext: boolean;
    label: string;
    budgetMs?: number;
    origin?: { left: number; top: number };
  },
): Promise<ShapeRoundSeries> {
  const { rounds, perRound, oneContext, label } = opts;
  const budgetMs = opts.budgetMs ?? READBACK_TIMEOUT_MS;
  // Bottom-left of a 960x540 deck when the caller does not say; callers on a real deck pass a slot.
  const origin = opts.origin ?? { left: 20, top: 400 };
  const out: ShapeRound[] = [];
  let cutShort: string | undefined;
  /**
   * Queue one round's shapes.
   *
   * The slide is re-resolved every round even inside the long-lived context: only an id crosses a sync, never a handle. So the
   * long arm is production's code with its context left open, which is precisely the difference under test.
   */
  const queueRound = (context: PowerPoint.RequestContext, round: number) => {
    const slide = context.presentation.slides.getItemOrNullObject(slideId);
    for (let i = 0; i < perRound; i++) {
      const n = (round - 1) * perRound + i;
      // Small, and out of the way of the chart it is measured beside: 8pt cells on a 10pt pitch, GRID_COLS wide. WHERE that
      // footprint goes is the caller's to decide, as a hardcoded corner is a guess about the slide.
      const shape = slide.shapes.addGeometricShape(PowerPoint.GeometricShapeType.rectangle, {
        left: origin.left + (n % GRID_COLS) * GRID_PITCH,
        top: origin.top + Math.floor(n / GRID_COLS) * GRID_PITCH,
        width: GRID_CELL,
        height: GRID_CELL,
      });
      shape.name = `${label} r${round} #${i}`;
    }
  };
  if (oneContext) {
    try {
      // One deadline for the whole series, because the series IS one context. Rounds land in `out` as they complete, so a
      // deadline that fires still leaves every round that finished before it.
      await boundedRun(
        `timing ${rounds} shape rounds in one context`,
        async (context) => {
          for (let round = 1; round <= rounds; round++) {
            if (isStopRequested()) {
              cutShort = "the run was stopped";
              return;
            }
            const t0 = Date.now();
            queueRound(context, round);
            await context.sync();
            out.push({ round, ms: Date.now() - t0, shapes: perRound });
          }
        },
        budgetMs * rounds,
      );
    } catch (err) {
      cutShort = errorText(err);
    }
  } else {
    for (let round = 1; round <= rounds; round++) {
      if (isStopRequested()) {
        cutShort = "the run was stopped";
        break;
      }
      const t0 = Date.now();
      try {
        await boundedRun(
          "timing one shape round in its own context",
          async (context) => {
            queueRound(context, round);
            await context.sync();
          },
          budgetMs,
        );
      } catch (err) {
        cutShort = errorText(err);
        break;
      }
      out.push({ round, ms: Date.now() - t0, shapes: perRound });
    }
  }
  if (!cutShort && out.length < rounds) cutShort = `only ${out.length} of ${rounds} rounds came back`;
  trace("host", "timed shape rounds", { label, oneContext, got: out.length, of: rounds, cutShort });
  return cutShort ? { rounds: out, cutShort } : { rounds: out };
}
