/**
 * An opt-in, in-memory activity log for runs nobody can watch. `console.log` does not survive a crashed tab, and
 * PowerPoint on the web has crashed the tab. Off by default: a disabled `trace()` costs one boolean test and retains
 * nothing.
 *
 * Independent of the pane and of Office.js, so the renderer can write to it without importing either.
 */

export interface TraceEntry {
  /** Milliseconds since tracing was switched on, so a log reads as a timeline. */
  ms: number;
  /** Which part of the add-in spoke: "demo", "insert", "repair", "host". */
  scope: string;
  message: string;
  /** Structured extras. Keep small: a breadcrumb, not a heap dump. */
  data?: Record<string, unknown>;
}

/**
 * Entries kept before the oldest is dropped; an unbounded array in a struggling browser tab is the last thing to add
 * to.
 */
const MAX_ENTRIES = 2000;

/**
 * How much of one payload value may appear on a step line. A cap rather than a ban: the payloads that matter most
 * (timing series, lists of charts that lost their config) are arrays, and must not vanish from the step list or the
 * crash log.
 */
const STEP_VALUE_CHARS = 140;

/**
 * One payload value as it appears on a step line, or undefined to leave it off. `undefined` and the empty string are
 * left off (nothing to say); `0`, `false` and `null` are kept, they are answers.
 */
export function formatTraceValue(v: unknown): string | undefined {
  if (v === undefined || v === "") return undefined;
  // Capped like an object: a megabyte of text in one step would fill the crash log's quota (localStorage).
  if (typeof v === "string") return capStepString(v);
  if (v === null || typeof v !== "object") return String(v);
  // Objects and arrays, compactly. A circular payload degrades to a shape rather than losing the line.
  let text: string;
  try {
    text = JSON.stringify(v) ?? String(v);
  } catch {
    text = Array.isArray(v) ? `[${v.length} items]` : "{…}";
  }
  return capStepValue(text);
}

/**
 * A string over `STEP_VALUE_CHARS` keeps its first and its last words, with `…` between: a scenario's `detail` ends
 * with what the host did last, and `scripts/triage.mjs` looks for a known-host-bug signature in that last part.
 */
function capStepString(text: string): string {
  if (text.length <= STEP_VALUE_CHARS) return text;
  const tail = Math.floor((STEP_VALUE_CHARS - 1) / 2);
  return `${headOf(text, STEP_VALUE_CHARS - 1 - tail)}…${tailOf(text, tail)}`;
}

/**
 * The first `n` UTF-16 units of `text`, less a trailing high surrogate: a cut between the halves of a pair leaves a
 * lone one.
 */
function headOf(text: string, n: number): string {
  const head = text.slice(0, n);
  const last = head.charCodeAt(head.length - 1);
  return last >= 0xd800 && last <= 0xdbff ? head.slice(0, -1) : head;
}

/** The last `n` UTF-16 units of `text`, less a leading low surrogate, for the same reason. */
function tailOf(text: string, n: number): string {
  const tail = n > 0 ? text.slice(text.length - n) : "";
  const first = tail.charCodeAt(0);
  return first >= 0xdc00 && first <= 0xdfff ? tail.slice(1) : tail;
}

function capStepValue(text: string): string {
  return text.length > STEP_VALUE_CHARS ? `${headOf(text, STEP_VALUE_CHARS - 1)}…` : text;
}

/**
 * One trace entry as one line: the single rendering the pane's step list and the crash log both use, so they cannot
 * disagree.
 */
export function formatTraceLine(e: TraceEntry): string {
  const bits = Object.entries(e.data ?? {})
    .map(([k, v]) => {
      const text = formatTraceValue(v);
      return text === undefined ? undefined : `${k}=${text}`;
    })
    .filter((b): b is string => b !== undefined)
    .join(" ");
  const secs = String(Math.round(e.ms / 100) / 10).padStart(6);
  return `${secs}s  ${e.scope}  ${e.message}${bits ? `  ${bits}` : ""}`;
}

let enabled = false;
let startedAt = 0;
let entries: TraceEntry[] = [];
let dropped = 0;

/** Turn the log on or off. Switching on clears whatever came before. */
export function setTracing(on: boolean): void {
  enabled = on;
  if (on) {
    entries = [];
    dropped = 0;
    startedAt = Date.now();
  }
}

/** Whether tracing is currently recording. */
export function tracing(): boolean {
  return enabled;
}

/**
 * The trace's own clock (ms since tracing was switched on), or `null` when tracing is off. Exported so anything else
 * that stamps times into the same round file uses one origin; two origins made every sample-to-trace cross-reference
 * off by a constant.
 */
export function traceElapsed(): number | null {
  return enabled ? Date.now() - startedAt : null;
}

/**
 * What every line written right now is ABOUT, set by the caller. A deck-wide rescale redraws charts through one call
 * each, and every line from those calls would say `index: 0`; the caller names the chart once instead. Merged UNDER
 * the payload, so a call site that names the same key still wins.
 */
let subject: Record<string, unknown> | undefined;

/**
 * Run `fn` with `about` attached to every trace line it writes. The previous subject is restored on the way out,
 * including on a throw. Nested subjects merge. Strictly sequential: two overlapping `traceAbout` calls in flight
 * would mislabel each other's lines, so a concurrent caller must not use this.
 */
export async function traceAbout<T>(about: Record<string, unknown>, fn: () => Promise<T>): Promise<T> {
  const prev = subject;
  subject = { ...prev, ...about };
  try {
    return await fn();
  } finally {
    subject = prev;
  }
}

/** What the log would currently attach. Test seam. */
export function traceSubject(): Record<string, unknown> | undefined {
  return subject;
}

/**
 * Be told that a run did SOMETHING, whether or not tracing is recording. The pane's silence watchdog needs the fact
 * that a step happened (no payload, no stringification) in every pane, not only when a harness subscriber has tracing
 * on. One listener, replaced rather than accumulated, as with `onTrace`.
 */
let pulse: (() => void) | undefined;
export function onTracePulse(cb: (() => void) | undefined): void {
  pulse = cb;
}

/** Record one step. A no-op, and specifically not a stringification, when tracing is off. */
export function trace(scope: string, message: string, data?: Record<string, unknown>): void {
  // BEFORE the enabled check: the watchdog (see `onTracePulse`) must hear every step.
  try {
    pulse?.();
  } catch {
    /* a broken listener must not cost the run its step */
  }
  if (!enabled) return;
  // Copy the payload: the log records what was true when it was written, so a caller that mutates its object
  // afterwards must not rewrite history.
  const payload = subject || data ? { ...subject, ...data } : undefined;
  const entry: TraceEntry = { ms: Date.now() - startedAt, scope, message, ...(payload ? { data: payload } : {}) };
  entries.push(entry);
  // A watcher's failure must not cost the log its entry.
  try {
    watcher?.(entry);
  } catch {
    /* the window is broken; the record is not */
  }
  if (entries.length > MAX_ENTRIES) {
    entries.shift();
    dropped++;
  }
}

/**
 * Something that wants to SEE each step as it happens. A run log is downloadable only once the run ends, and the runs
 * that most need explaining never end (a wedged host, a crashed tab); what is already on screen survives that. One
 * subscriber, replaced rather than accumulated.
 */
let watcher: ((e: TraceEntry) => void) | undefined;

/** Watch every step as it is recorded. Pass undefined to stop watching. */
export function onTrace(cb: ((e: TraceEntry) => void) | undefined): void {
  watcher = cb;
}

/**
 * A marker for "everything from here on", so a caller can later ask for only the entries its own operation produced;
 * the buffer spans every operation since tracing was switched on. Counts dropped entries too, so it stays valid as
 * the ring turns.
 */
export function traceMark(): number {
  return entries.length + dropped;
}

/** Tallies that make a long trace legible without reading all of it. */
export interface TraceSummary {
  /** Every distinct scope+message, commonest first. */
  steps: { scope: string; message: string; n: number }[];
  /** Every distinct failure reason, commonest first — see `PROBLEM_KEYS`. */
  problems: { text: string; n: number }[];
}

/**
 * The `data` keys that carry a reason something went wrong; call sites use whichever word fits, so the tally reads
 * all three.
 */
const PROBLEM_KEYS = ["error", "why", "reason"];

/**
 * Longest kept per distinct problem string; Office.js error text carries a `debugInfo` blob that repeats the message.
 */
const PROBLEM_MAX = 120;

function summarise(list: TraceEntry[]): TraceSummary {
  const steps = new Map<string, { scope: string; message: string; n: number }>();
  const problems = new Map<string, number>();
  for (const e of list) {
    // The pair as JSON, not a NUL-joined string: one NUL byte makes grep classify the whole file as binary.
    const key = JSON.stringify([e.scope, e.message]);
    const hit = steps.get(key);
    if (hit) hit.n++;
    else steps.set(key, { scope: e.scope, message: e.message, n: 1 });
    for (const k of PROBLEM_KEYS) {
      const v = e.data?.[k];
      if (typeof v !== "string" || !v) continue;
      const text = v.slice(0, PROBLEM_MAX);
      problems.set(text, (problems.get(text) ?? 0) + 1);
    }
  }
  const byCount = <T extends { n: number }>(a: T, b: T) => b.n - a.n;
  return {
    steps: [...steps.values()].sort(byCount),
    problems: [...problems.entries()].map(([text, n]) => ({ text, n })).sort(byCount),
  };
}

/**
 * The log, oldest first, plus how many entries fell off the front. Pass a mark from `traceMark()` to get only what
 * happened after it. `summary` comes first because it is what gets read first.
 */
export function traceLog(since = 0): { summary: TraceSummary; entries: TraceEntry[]; dropped: number } {
  // `dropped` shifts the buffer's start, so a mark is measured against the same absolute scale.
  const from = Math.max(0, since - dropped);
  const slice = entries.slice(from).map((e) => ({ ...e, ...(e.data ? { data: { ...e.data } } : {}) }));
  return { summary: summarise(slice), entries: slice, dropped };
}
