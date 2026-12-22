/**
 * Describing the host for the trace: requirement sets, extended logging, and the round environment.
 */
import { trace } from "../core/trace";
import { errorText } from "./office-error-text";
import { canInsertPicture, canInsertSlidesFromBase64, requirementSets } from "./host-support";
import { replayDeckStyleVerdict } from "./deck-style";
import { slideSize } from "./slide-size";

/**
 * What this tab is, and how long it has been one.
 *
 * Recorded once per round because half the hypotheses this project has
 * entertained are about the ENVIRONMENT — the tab's age most of all, which has
 * been alive as a candidate for ten rounds with nothing measuring it. Every one
 * of these is free (no host round trip) and constant for the round, so it costs
 * one trace line and can never evict anything that matters.
 *
 * Everything is optional because every one of these APIs is absent somewhere:
 * `Office.context.diagnostics` predates nothing but is not in the fake,
 * `performance.memory` is Chromium-only, and a missing value must read as
 * "not available" rather than as a number.
 */
export interface RoundEnvironment {
  /** Host, platform and version as Office itself reports them. */
  host?: string;
  platform?: string;
  officeVersion?: string;
  /** Requirement sets this host admits to. */
  requirementSets: string[];
  /**
   * Milliseconds since this DOCUMENT was created — the tab's age at round
   * start, which is the number "does a long-lived session degrade" needs and
   * has never had. `performance.timeOrigin` is when the page began; a round
   * that starts twenty minutes in says so.
   */
  tabAgeMs?: number;
  /** JS heap in MB, when the browser exposes it. Chromium does; others do not. */
  heapUsedMb?: number;
  heapLimitMb?: number;
  /** Viewport, because the live canvas is the bottleneck and its size is part of that. */
  viewport?: string;
}

/** Read the round's environment. No host round trip — every source is local. */
export function roundEnvironment(): RoundEnvironment {
  // EVERY read here is in a try, including the requirement sets. This function
  // is evaluated as an argument to `trace("round starting", …)`, so anything it
  // throws does not degrade the environment block — it deletes the round-start
  // line entirely, which is the one line that says which deck a round that dies
  // died on. Found by `pane-host-actions.test.ts` on the first run, in exactly
  // that form: eight tests red because a diagnostic threw where no diagnostic
  // had been before.
  let sets: string[] = [];
  try {
    sets = requirementSets();
  } catch {
    /* a host that will not enumerate its API surface still has a round to log */
  }
  const env: RoundEnvironment = { requirementSets: sets };
  try {
    const d = (Office as unknown as { context?: { diagnostics?: Record<string, unknown> } })?.context?.diagnostics;
    if (d) {
      if (typeof d.host === "string") env.host = d.host;
      if (typeof d.platform === "string") env.platform = d.platform;
      if (typeof d.version === "string") env.officeVersion = d.version;
    }
  } catch {
    /* diagnostics is not everywhere, and a missing environment must not cost a round */
  }
  try {
    const perf = globalThis.performance as
      (Performance & { memory?: { usedJSHeapSize: number; jsHeapSizeLimit: number } }) | undefined;
    if (perf && typeof perf.now === "function") env.tabAgeMs = Math.round(perf.now());
    const mem = perf?.memory;
    if (mem) {
      env.heapUsedMb = Math.round(mem.usedJSHeapSize / 1048576);
      env.heapLimitMb = Math.round(mem.jsHeapSizeLimit / 1048576);
    }
  } catch {
    /* same */
  }
  try {
    const w = globalThis as unknown as { innerWidth?: number; innerHeight?: number };
    if (w.innerWidth && w.innerHeight) env.viewport = `${w.innerWidth}x${w.innerHeight}`;
  } catch {
    /* same */
  }
  return env;
}

/**
 * Write the host's identity and capabilities into the trace.
 *
 * Called once when tracing starts. Every investigation in this project has
 * begun by guessing at these — which requirement sets the host admits to,
 * whether the one-call insert was even available — and guessing wrong at
 * least once. They cost one line each and answer the first three questions
 * anyone asks of a log.
 */
export function traceEnvironment(build: string): void {
  const d = (() => {
    try {
      return Office.context?.diagnostics;
    } catch {
      return undefined;
    }
  })();
  // Anything the deck-style read concluded BEFORE tracing was on. See
  // `replayDeckStyleVerdict` — without this the round file cannot see it at all.
  replayDeckStyleVerdict();
  trace("host", "environment", {
    build,
    host: d?.host,
    platform: d?.platform,
    version: d?.version,
    // Whether the host will tell us what it actually ran. See `enableExtendedErrorLogging`.
    extendedErrors: enableExtendedErrorLogging(),
    // Every published set, not only the ones this add-in gates on. A log that
    // reports "1.5, 1.8" leaves a reader unable to tell a host that stops at
    // 1.5 from one that has 1.9 and simply is not asked — and the gap between
    // "what the host has" and "what we use" is where the next `setSelectedShapes`
    // is hiding. It cost months to find that one, and the log could have said.
    requirementSets: requirementSets(),
    canInsertSlidesFromBase64: canInsertSlidesFromBase64(),
    canInsertPicture: canInsertPicture(),
  });
  // Asynchronous, so it lands as its own trace line rather than holding up the
  // one above — and the SOURCE goes in it, because "960x540" read off PageSetup
  // and "960x540" assumed because nothing answered are the same two numbers
  // with completely different weight behind them. A run log that cannot tell
  // them apart cannot explain a mis-placed chart.
  void slideSize()
    .then((s) => trace("host", "slide size", { ...s }))
    // SAY SO WHEN IT DOES NOT ANSWER, and this was `.catch(() => {})`. The
    // paragraph above is the argument against that: the source of the number is
    // load-bearing because a run log that cannot tell a read size from an assumed
    // one cannot explain a mis-placed chart. An absent line is the worst of the
    // three states — it does not even say which of the other two it would have
    // been — and absent is exactly what a swallowed rejection leaves.
    //
    // No recursion risk: `trace` does not reach the host, so a failing
    // `slideSize` cannot make this line fail in turn.
    .catch((err: unknown) => trace("host", "slide size unavailable", { error: errorText(err) }));
}

/**
 * Ask Office.js to record the statements it actually sent, not a summary.
 *
 * Every `debugInfo` in every real-host log this project owns ends the same way:
 * `"fullStatements":["Please enable config.extendedErrorLogging to see full
 * statements."]`. What survives without it is `surroundingStatements`, a
 * pretty-printed excerpt — and that excerpt is not enough to answer the
 * question the last four rounds have turned on.
 *
 * The question, concretely. Office.js rewrites a resolved
 * `getItemOrNullObject(id)` proxy's object path to `getItem(id)`, so a
 * statement reading `slides.getItem(...)` normally means "a handle held across
 * a sync" — the thing this whole file is built to avoid. But run 9 printed
 * exactly that for `settleAndTagChart`, whose slide and shape are both resolved
 * fresh inside a first sync of their own, which cannot have been rewritten.
 * Either the printer collapses the two forms under some condition, or that
 * batch was not the one it appeared to be. Both readings fit; neither can be
 * argued to a conclusion from an excerpt, and one of them says the settle is
 * repairable while the other says it never ran.
 *
 * So: stop reasoning, and make the host answer. `fullStatements` names the real
 * call. It costs one assignment and, bounded by `trimDebugInfo`, a few lines
 * per error in the log.
 *
 * Returns what happened, for the environment line — an older host without
 * `OfficeExtension.config` is a perfectly ordinary outcome, and a reader
 * looking at a log with no full statements in it should be able to tell "the
 * host would not" from "nobody asked".
 */
export function enableExtendedErrorLogging(): boolean {
  try {
    const cfg = (globalThis as { OfficeExtension?: { config?: { extendedErrorLogging?: boolean } } }).OfficeExtension
      ?.config;
    if (!cfg) return false;
    cfg.extendedErrorLogging = true;
    return cfg.extendedErrorLogging === true;
  } catch {
    return false;
  }
}
