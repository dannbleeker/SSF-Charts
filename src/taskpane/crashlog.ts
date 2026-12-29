import { setTestRunProbe } from "./status";

/**
 * The record that survives the runs which do not end: the steps and findings of a run are mirrored to `localStorage`,
 * the one store of a task pane that outlives its JavaScript context, and the next open offers a run that was never
 * saved for download.
 *
 * Deliberately NOT done:
 * - Structured trace entries. Only the formatted one-line steps are kept; the trace's objects run to 160 KB.
 *   The run's FINDINGS (the probe's answer sheet, each scenario's verdict) are kept, a few KB.
 * - A write per step. Writes are debounced, so a crash costs at most the last `FLUSH_MS`.
 * - Throwing. Storage can be absent, disabled or full, and none of that may fail a run: every path here swallows.
 */

/** The run being written now. Overwritten at the start of each run. */
const LIVE_KEY = "ssf-charts.crashlog.live.v1";
/**
 * The most recent unsaved run that was left behind. Kept apart from the live slot so that starting a new run (the
 * natural reaction to a crash) cannot overwrite its evidence.
 */
const KEPT_KEY = "ssf-charts.crashlog.kept.v1";

/** Steps kept: about 200 KB against a store of about 5 MB. */
const MAX_STEPS = 2000;

/** How long writes are batched for. A crash costs at most this much record. */
const FLUSH_MS = 400;

/**
 * Findings kept, and how big one may be. The count is headroom; the size cap does the work (characters of the JSON,
 * not bytes): a finding is caller-supplied and shares the ~5 MB store with the step log. Over the cap the finding is
 * replaced by a note, so one oversized value is lost, never the record.
 */
const MAX_FINDINGS = 40;
const MAX_FINDING_CHARS = 128 * 1024;

/** Does this name a crash log, under either name it has had? */
function isCrashLogKind(kind: unknown): boolean {
  return kind === "ssf-charts-crash-log" || kind === "powerchart-crash-log";
}

/** One captured run, as written to storage and handed back for download. */
export interface CrashLog {
  /** BOTH SPELLINGS ARE READ, the new one is written: archived crashes under `crashes/` carry `powerchart-crash-log`. */
  kind: "ssf-charts-crash-log" | "powerchart-crash-log";
  build: string;
  host: string;
  /** What the run was: "self-test", "demo deck (file)", … */
  label: string;
  /** Which run this is, counting up across pane reloads. A counter, not a timestamp: a clock can tie or move backwards. */
  seq: number;
  startedAt: string;
  /** Set only when the run ended normally. */
  finishedAt?: string;
  /**
   * Set when this run's file was actually handed to the browser. Separate from `finishedAt`: the absence of THIS is
   * what makes a run recoverable, while `finishedAt` says whether it crashed (the offer's wording).
   */
  savedAt?: string;
  /** How many steps were recorded before the cap dropped the oldest. */
  dropped: number;
  /** Formatted one-line steps, OLDEST FIRST — the reading order for a file. */
  steps: string[];
  /** The round's FINDINGS, as opposed to its narration: a step says a scenario started, not what it concluded. Bounded (see `MAX_FINDINGS`). */
  findings?: { key: string; value: unknown }[];
}

/**
 * The store, or null where there is not one. Never throws.
 *
 * Touched, not merely looked up: with third-party cookies blocked (a task pane is a third-party frame) `localStorage`
 * exists but throws at use. The touch is a READ, not a write, so a full store still lets a crashed run's record be
 * read back; whether a write fits is `flush`'s question.
 */
function store(): Storage | null {
  try {
    const s = window.localStorage;
    s.getItem("ssf-charts.crashlog.probe");
    return s;
  } catch {
    return null;
  }
}

function read(key: string): CrashLog | null {
  const s = store();
  if (!s) return null;
  try {
    const raw = s.getItem(key);
    if (!raw) return null;
    const parsed = JSON.parse(raw) as CrashLog;
    // An older build's record or a half-written one must not reach the UI as sound.
    return parsed && isCrashLogKind(parsed.kind) && Array.isArray(parsed.steps) ? parsed : null;
  } catch {
    return null;
  }
}

/** Live state. Held in memory and mirrored to storage on the flush timer. */
let live: CrashLog | null = null;
/** Whether a test run is going now. The record of one that threw stays open, for the offer to download it, and that run goes no longer. */
let running = false;
/** Asked by "Download run log", and by the pane's note about a silent host: only then is there a crashed run to download. */
export const isRecording = (): boolean => running;
/** The action that ran the run is over, however it ended. */
export const runEnded = (): void => void (running = false);
setTestRunProbe(isRecording);
let timer: ReturnType<typeof setTimeout> | undefined;

/** Write the live record out. On a full store the newest half of the steps is retried once rather than abandoned. */
function flush(): void {
  const s = store();
  if (!s || !live) return;
  try {
    s.setItem(LIVE_KEY, JSON.stringify(live));
  } catch {
    try {
      // The COPY is halved, never the record in memory: a store that stays full would otherwise halve it at every flush.
      const half = Math.floor(live.steps.length / 2);
      s.setItem(LIVE_KEY, JSON.stringify({ ...live, dropped: live.dropped + half, steps: live.steps.slice(half) }));
    } catch {
      /* nothing to be done, and nothing worth failing a run over */
    }
  }
}

function schedule(): void {
  if (timer !== undefined) return;
  timer = setTimeout(() => {
    timer = undefined;
    flush();
  }, FLUSH_MS);
}

/**
 * Write out now, without waiting for the timer. The pane calls it on `pagehide` (tab close, navigation), which does
 * NOT fire when PowerPoint's own "Sorry, we ran into a problem" takes the frame: only the short timer covers that.
 */
export function flushCrashLog(): void {
  if (timer !== undefined) {
    clearTimeout(timer);
    timer = undefined;
  }
  flush();
}

/** Start recording a run. The previous live record, if its file was never saved, is first promoted to the kept slot. */
export function beginCrashLog(meta: { build: string; host: string; label: string }): void {
  const s = store();
  if (!s) return;
  const previous = read(LIVE_KEY);
  // Promoted on UNSAVED, not on unfinished: a finished run whose file never reached the disk is as worth keeping.
  if (previous && !previous.savedAt && (previous.steps.length || previous.findings?.length)) {
    try {
      s.setItem(KEPT_KEY, JSON.stringify(previous));
    } catch {
      /* the store is full; the live record below matters more */
    }
  }
  live = {
    kind: "ssf-charts-crash-log",
    build: meta.build,
    host: meta.host,
    label: meta.label,
    // One past the highest run recorded; either slot can hold it.
    seq: Math.max(previous?.seq ?? 0, read(KEPT_KEY)?.seq ?? 0) + 1,
    startedAt: new Date().toISOString(),
    dropped: 0,
    steps: [],
  };
  running = true;
  flush();
}

/** Record one step, oldest first: the line the Live steps list has already formatted, so file and screen agree. */
export function recordCrashStep(line: string): void {
  if (!live) return;
  live.steps.push(line);
  if (live.steps.length > MAX_STEPS) {
    live.steps.shift();
    live.dropped++;
  }
  schedule();
}

/**
 * Record one FINDING (a probe answer sheet, a scenario verdict) as soon as it exists. Never throws; does nothing when
 * no run is being recorded. `key` is what the reader looks for (`"hostAnswers"`, `"selftest:<scenario>"`); recording a
 * key again replaces its value.
 */
export function recordCrashFinding(key: string, value: unknown): void {
  if (!live) return;
  let stored: unknown = value;
  try {
    const size = JSON.stringify(value)?.length ?? 0;
    if (size > MAX_FINDING_CHARS) stored = `[dropped: ${size} characters, over the ${MAX_FINDING_CHARS}-character cap]`;
  } catch {
    // A value that will not serialise would take the whole record down with it.
    stored = "[dropped: not serialisable]";
  }
  live.findings ??= [];
  const at = live.findings.findIndex((f) => f.key === key);
  if (at >= 0) live.findings[at] = { key, value: stored };
  else live.findings.push({ key, value: stored });
  // Oldest out, but never the first: it is the host's answer sheet, which the scenarios after it are read against.
  while (live.findings.length > MAX_FINDINGS) live.findings.splice(1, 1);
  schedule();
}

/** Mark the run finished. `saved` defaults to false and is passed deliberately: only a file actually handed over makes the record unrecoverable. */
export function endCrashLog(saved = false): void {
  runEnded();
  if (!live) return;
  live.finishedAt = new Date().toISOString();
  if (saved) live.savedAt = live.finishedAt;
  if (timer !== undefined) {
    clearTimeout(timer);
    timer = undefined;
  }
  flush();
  live = null;
}

/**
 * The run's file has now reached the user (the explicit save button): stop offering it. Marks the LIVE slot as well
 * as the KEPT one, because a blocked auto-download leaves a finished run in LIVE.
 */
export function markCrashLogSaved(): void {
  const s = store();
  if (!s) return;
  const stamp = new Date().toISOString();
  if (live) {
    live.savedAt = stamp;
    flush();
  }
  for (const key of [LIVE_KEY, KEPT_KEY]) {
    const rec = read(key);
    if (!rec || rec.savedAt) continue;
    rec.savedAt = stamp;
    try {
      s.setItem(key, JSON.stringify(rec));
    } catch {
      /* full store — the record simply stays on offer, which is the safe way round */
    }
  }
}

/**
 * The most recent run whose file the user has not got: crashed, or finished and never saved (a task pane can refuse a
 * download, and a host that dies takes an in-flight one with it).
 *
 * Both slots can hold one, and the LATER (higher `seq`) wins: after two crashes in a row the second is the run the
 * user was watching.
 */
export function recoverCrashLog(): CrashLog | null {
  // Worth offering when it holds a step or a finding: steps are only recorded when Verbose trace is ticked.
  const worthKeeping = (r: CrashLog | null): r is CrashLog =>
    !!r && !r.savedAt && (r.steps.length > 0 || (r.findings?.length ?? 0) > 0);
  const crashed = [read(KEPT_KEY), read(LIVE_KEY)].filter(worthKeeping);
  // A record written before `seq` existed sorts as 0, behind any newer one.
  return crashed.sort((a, b) => (b.seq ?? 0) - (a.seq ?? 0))[0] ?? null;
}

/** Forget the recovered run, once it has been saved. Another in the other slot stays, and is offered at the next start. */
export function clearCrashLog(saved: CrashLog): void {
  const s = store();
  if (!s) return;
  const holds = (key: string) => {
    const r = read(key);
    return !r || (r.startedAt === saved.startedAt && r.seq === saved.seq);
  };
  try {
    if (holds(KEPT_KEY)) s.removeItem(KEPT_KEY);
    // Never the LIVE slot while a run is recording: that is its evidence.
    if (!live && holds(LIVE_KEY)) s.removeItem(LIVE_KEY);
  } catch {
    /* nothing to clear it with */
  }
}

/** Test-only: drop in-memory state so one test's run cannot leak into the next. Storage is the fixture's to clear. */
export function _resetCrashLogForTest(): void {
  if (timer !== undefined) clearTimeout(timer);
  timer = undefined;
  live = null;
  running = false;
}
