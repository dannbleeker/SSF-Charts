/**
 * Dynamic imports that say something useful when a deploy has moved underneath the pane.
 *
 * Vite gives every chunk a content hash and a deploy replaces the whole `assets/` directory, so a pane left open across a
 * release holds an `index.html` naming chunks the server no longer has, and the first deck insert after it fails with the
 * browser's raw "Failed to fetch dynamically imported module: <url>". `isStaleBuild` recognises the wording and the
 * caller says what happened and what to do. It does NOT reload the pane itself: `location.reload()` in an Office task
 * pane raises a beforeunload prompt over the user's unsaved deck.
 *
 * WHAT IT CANNOT SAY IS WHY. `import()` rejects with ONE message for a dropped connection, a DNS or proxy failure, a 5xx
 * and a 404 alike (Chromium's module-script fetcher returns the same null for all of them), and Firefox's and Safari's
 * wordings are no more specific. Telling them apart would take a new network request from a pane that makes one, so the
 * sentence names BOTH causes. The advice is right for both: the browser keeps a failed module fetch for the life of the
 * page, so only a fresh pane can load it.
 */
import { say } from "./said";

/** Thrown in place of the browser's own message when a chunk would not load. */
export class StaleBuildError extends Error {
  constructor(
    readonly what: string,
    readonly cause?: unknown,
  ) {
    super(
      say(
        "Part of SSF Charts ({what}) could not be loaded — either the connection dropped or SSF Charts was updated since this pane was opened. Close the pane and open it again — your slides are untouched.",
        { what },
      ),
    );
    this.name = "StaleBuildError";
  }
}

/** String(x) that cannot throw: `Object.create(null)` and a throwing `toString` both make the plain call throw. */
export function safeString(x: unknown): string {
  try {
    return String(x ?? "");
  } catch {
    return "";
  }
}

/**
 * Whether this error is a module chunk that would not load, because the server no longer has it or it could not be
 * reached (the wording cannot say which).
 *
 * Three wordings, one per engine: a check matching only Chrome would give the honest message on one browser and the raw
 * one on the others. A bare `TypeError: Failed to fetch` is deliberately NOT matched: it is the wording of `fetch()`,
 * never of `import()`, so some other request failed.
 */
export function isStaleBuild(err: unknown): boolean {
  const msg = err instanceof Error ? err.message : safeString(err);
  return (
    // Chromium-based hosts.
    /failed to fetch dynamically imported module/i.test(msg) ||
    // Firefox.
    /error loading dynamically imported module/i.test(msg) ||
    // Safari, including the iPad host.
    /importing a module script failed/i.test(msg)
  );
}

/**
 * Load a chunk, and turn "the file would not load" into a sentence. Anything else is rethrown untouched: a genuine bug
 * inside the module must not be dressed up as a load failure.
 */
export async function lazy<T>(load: () => Promise<T>, what: string): Promise<T> {
  try {
    return await load();
  } catch (err) {
    if (isStaleBuild(err)) throw new StaleBuildError(what, err);
    throw err;
  }
}
