/**
 * Turning what the host threw into a line a person can act on.
 *
 * Nothing here talks to Office.js: every function takes an `unknown` and returns text, so it can be tested without a host.
 * `errorText`, `stepOf` and `trimDebugInfo` are re-exported from `powerpoint.ts`.
 */
import { isStaleBuild, safeString, StaleBuildError } from "./lazy";
/** Where an error was when it escaped, attached to the error itself; `errorText` reports it as the phase. */
export const STEP_KEY = "__powerchartStep";

/**
 * How many of `fullStatements` a trace keeps at each end. See `trimDebugInfo`. The head carries the handles the batch
 * opened with, the tail what it was doing when it stopped.
 */
const FULL_STATEMENT_ENDS = 10;

/**
 * The longest a single statement may be in a recorded error. ONE statement can carry a whole deck: Office echoes the
 * argument of `insertSlidesFromBase64` back in the statement (measured: ~100KB of base64), so trimming the COUNT of
 * statements is not enough. The call is the diagnosis; the bytes it was handed are not.
 */
const STATEMENT_MAX_CHARS = 200;

function trimStatement(s: unknown): unknown {
  if (typeof s !== "string" || s.length <= STATEMENT_MAX_CHARS) return s;
  return `${s.slice(0, STATEMENT_MAX_CHARS)}… ${s.length - STATEMENT_MAX_CHARS} more char(s)`;
}

/**
 * Cut `debugInfo.fullStatements` down to something a run log can carry.
 *
 * `extendedErrorLogging` (see `traceEnvironment`) makes Office.js fill that array in with the WHOLE batch.
 *
 * BOTH ends are kept: the failing statement is not always last. Office.js reports it separately in `statement`, and
 * `surroundingStatements` centres its `>>>>>` marker on it; that marker was seen on the FIRST statement of a batch.
 * The head also holds the batch's opening handles: a slide printed as `slides.getItem("282#…")` annotated "originally
 * getItemOrNullObject" does not mean a held handle, it is how a resolved proxy prints (measured).
 *
 * Pure, so the trimming can be tested without PowerPoint.
 */
export function trimDebugInfo(info: unknown): unknown {
  if (!info || typeof info !== "object") return info;
  const rec = info as Record<string, unknown>;
  const full = Array.isArray(rec.fullStatements) ? rec.fullStatements : undefined;
  const tooMany = full !== undefined && full.length > FULL_STATEMENT_ENDS * 2 + 1;
  const long = (v: unknown) => typeof v === "string" && v.length > STATEMENT_MAX_CHARS;
  const tooLong =
    long(rec.statement) ||
    (Array.isArray(rec.surroundingStatements) && rec.surroundingStatements.some(long)) ||
    (full?.some(long) ?? false);
  // Returned untouched (same object) when there is nothing to trim: a caller may compare identity.
  if (!tooMany && !tooLong) return info;

  const kept = tooMany
    ? [
        ...full!.slice(0, FULL_STATEMENT_ENDS),
        `… ${full!.length - FULL_STATEMENT_ENDS * 2} statement(s) dropped from the middle`,
        ...full!.slice(full!.length - FULL_STATEMENT_ENDS),
      ]
    : full;
  return {
    ...rec,
    ...(rec.statement !== undefined ? { statement: trimStatement(rec.statement) } : {}),
    ...(Array.isArray(rec.surroundingStatements)
      ? { surroundingStatements: rec.surroundingStatements.map(trimStatement) }
      : {}),
    ...(kept ? { fullStatements: kept.map(trimStatement) } : {}),
  };
}

/**
 * The phase label `step` attached to an error, if it carries one.
 *
 * Exported because a caller sometimes has to tell WHICH operation timed out: `isTimeout` cannot, every bounded wait
 * produces the same kind of error.
 */
export function stepOf(err: unknown): string | undefined {
  if (!err || typeof err !== "object") return undefined;
  const at = (err as Record<string, unknown>)[STEP_KEY];
  return typeof at === "string" ? at : undefined;
}

/**
 * What the pane says when something was thrown that carries no message and no code. English here because this file
 * knows nothing of the pane; the pane's catalogue holds the same text and translates it.
 */
export const NO_ERROR_DETAIL = "The action failed, and the host gave no reason.";

/** The message of a thrown value, or undefined when it has none worth printing. */
function messageOf(err: object, message: unknown): string | undefined {
  if (typeof message === "string" && message.trim() !== "") return message;
  if (err instanceof Error) return undefined;
  const text = safeString(err);
  return text.trim() === "" || text === "[object Object]" ? undefined : text;
}

/**
 * Everything an Office.js error knows. A RichApi.Error's `message` is usually generic ("An internal error has
 * occurred"); the failing command and why live in `code` and `debugInfo`, which String(err) drops.
 */
export function errorText(err: unknown): string {
  // Nothing thrown that says anything: `throw undefined`, `throw ""`.
  if (err === undefined || err === null) return NO_ERROR_DETAIL;
  if (typeof err !== "object") {
    const text = safeString(err);
    return text.trim() === "" ? NO_ERROR_DETAIL : text;
  }
  // A chunk the server no longer has is said as one sentence, here rather than at each call site; the raw form is caught
  // too, so an import made without `lazy` does not report a URL. No `code=` or `debugInfo=`: there is no host refusal.
  if (isStaleBuild(err)) {
    return err instanceof StaleBuildError ? err.message : new StaleBuildError("one of its parts", err).message;
  }
  const e = err as { message?: unknown; code?: string; debugInfo?: unknown };
  // `Error("")`, `{}` and `{ code }` carry no words.
  const head = messageOf(err, e.message);
  const bits = head ? [head] : [];
  // No words and no code: say so in a sentence, ahead of whatever else is known.
  if (!head && !e.code) bits.push(NO_ERROR_DETAIL);
  // The phase the add-in was in: Office.js says what it refused, this says what we were doing.
  const at = (err as Record<string, unknown>)[STEP_KEY];
  if (typeof at === "string") bits.push(`at=${at}`);
  if (e.code) bits.push(`code=${e.code}`);
  if (e.debugInfo) {
    try {
      bits.push(`debugInfo=${JSON.stringify(trimDebugInfo(e.debugInfo))}`);
    } catch {
      /* not serialisable — the message and code still carry */
    }
  }
  return bits.join(" | ");
}
