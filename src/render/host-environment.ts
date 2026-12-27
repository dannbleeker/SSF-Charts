/**
 * Describing the host for the trace: requirement sets, extended logging, and the round environment.
 */
import { trace } from "../core/trace";
import { errorText } from "./office-error-text";
import { canInsertPicture, canInsertSlidesFromBase64, requirementSets } from "./host-support";
import { replayDeckStyleVerdict } from "./deck-style";
import { slideSize } from "./slide-size";

/**
 * What this tab is, and how long it has been one: recorded once per round, with no host round trip. Everything is optional
 * because each of these APIs is absent somewhere (`performance.memory` is Chromium-only); a missing value reads as "not
 * available", never as a number.
 */
export interface RoundEnvironment {
  /** Host, platform and version as Office itself reports them. */
  host?: string;
  platform?: string;
  officeVersion?: string;
  /** Requirement sets this host admits to. */
  requirementSets: string[];
  /** Milliseconds since this document was created (`performance.timeOrigin`): the tab's age at round start. */
  tabAgeMs?: number;
  /** JS heap in MB, when the browser exposes it. Chromium does; others do not. */
  heapUsedMb?: number;
  heapLimitMb?: number;
  /** Viewport size: the live canvas is the bottleneck. */
  viewport?: string;
}

/** Read the round's environment. No host round trip — every source is local. */
export function roundEnvironment(): RoundEnvironment {
  // Every read here is in a try, including the requirement sets: this is evaluated as an argument to `trace("round starting", …)`, so
  // a throw would delete the round-start line entirely, the one line that says which deck a round that dies died on.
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

/** Write the host's identity and capabilities into the trace; called once when tracing starts. */
export function traceEnvironment(build: string): void {
  const d = (() => {
    try {
      return Office.context?.diagnostics;
    } catch {
      return undefined;
    }
  })();
  // Replay what the deck-style read concluded before tracing was on (see `replayDeckStyleVerdict`).
  replayDeckStyleVerdict();
  trace("host", "environment", {
    build,
    host: d?.host,
    platform: d?.platform,
    version: d?.version,
    // Whether the host will tell us what it actually ran (see `enableExtendedErrorLogging`).
    extendedErrors: enableExtendedErrorLogging(),
    // Every published set, not only the ones this add-in gates on, so a log can tell a host that stops at 1.5 from one that has 1.9 and is not asked.
    requirementSets: requirementSets(),
    canInsertSlidesFromBase64: canInsertSlidesFromBase64(),
    canInsertPicture: canInsertPicture(),
  });
  // Asynchronous, so it lands as its own trace line. It carries the source: a size read off PageSetup and one assumed because nothing
  // answered are the same numbers with different weight.
  void slideSize()
    .then((s) => trace("host", "slide size", { ...s }))
    // Say so when it does not answer: an absent line would not tell read from assumed. No recursion risk: `trace` does not reach the host.
    .catch((err: unknown) => trace("host", "slide size unavailable", { error: errorText(err) }));
}

/**
 * Ask Office.js to record the statements it actually sent, not a summary. Without it every real-host `debugInfo` ends with
 * `"fullStatements":["Please enable config.extendedErrorLogging to see full statements."]` and only a pretty-printed excerpt
 * (`surroundingStatements`) survives, which cannot tell whether a statement reading `slides.getItem(...)` is a handle held across
 * a sync (Office.js rewrites a resolved `getItemOrNullObject(id)` path to `getItem(id)`) or the printer collapsing the two
 * forms. It costs one assignment and, bounded by `trimDebugInfo`, a few lines per logged error.
 *
 * Returns whether it took, for the environment line: an older host without `OfficeExtension.config` is ordinary, and the log
 * should tell "the host would not" from "nobody asked".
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
