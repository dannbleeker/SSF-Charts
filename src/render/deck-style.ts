/**
 * The deck's saved style: reading it with the reason it failed, and writing it; the theme palette.
 */
import { DECK_STYLE_NS, type DeckStyle, isEmptyStyle, styleFromXml, styleToXml } from "../core/deck-style";
import { trace } from "../core/trace";
import { errorText } from "./office-error-text";
import { ppRun } from "./host-run";
import { boundedRun, boundedSync, isTimeout } from "./host-deadline";
import { deckStyleTimeoutMs, READBACK_TIMEOUT_MS, SELECTION_TIMEOUT_MS } from "./host-timing";
import { supports } from "./host-support";

/**
 * The style this DECK carries (a presentation-scoped custom XML part, which travels with the file), or null when it carries none.
 * Needs PowerPointApi 1.7. Null on an older host, a deck with no part of ours, and any refusal: callers treat null as "this deck
 * says nothing", which leaves the user's own style in force. Never throws, since a style must not stop a draw.
 */
export async function readDeckStyle(): Promise<DeckStyle | null> {
  return (await readDeckStyleWithReason()).style;
}

/** What the last failed deck-style read concluded; see `replayDeckStyleVerdict`. */
let deckStyleVerdict: { message: string; data: Record<string, unknown> } | null = null;

/**
 * Re-emit what the deck-style read last concluded, when a round begins. The read fires from `Office.onReady`, before tracing is
 * on, so its trace lines would otherwise never reach the archive.
 */
export function replayDeckStyleVerdict(): void {
  if (!deckStyleVerdict) return;
  trace("deck-style", deckStyleVerdict.message, { ...deckStyleVerdict.data, observedBeforeTheRound: true });
}

/** Test-only: forget what the last read concluded. */
export function _resetDeckStyleVerdictForTest(): void {
  deckStyleVerdict = null;
}

/**
 * A cheaper question, asked only after the real read has failed, to say WHICH part failed: `getCount()` on the scoped collection
 * needs only the namespace lookup. If it answers, the fault is in `getOnlyItemOrNullObject` / `load` / `getXml`; if it also hangs,
 * the whole `customXmlParts` surface is unreachable. It never throws: a diagnostic must not break the path it diagnoses.
 */
async function probeWhyDeckStyleFailed(failedAt: string): Promise<void> {
  try {
    await ppRun(async (context) => {
      const parts = (
        context.presentation as unknown as {
          customXmlParts: { getByNamespace(ns: string): { getCount(): { value: number } } };
        }
      ).customXmlParts;
      const count = parts.getByNamespace(DECK_STYLE_NS).getCount();
      await boundedSync(context, "counting the deck's style parts", deckStyleTimeoutMs());
      deckStyleVerdict = {
        message: "the namespace IS reachable — the fault is further in",
        data: {
          parts: count.value,
          // Read off the failure, not asserted: the read has more than one call that can fail.
          failedAt,
        },
      };
      trace("deck-style", deckStyleVerdict.message, deckStyleVerdict.data);
    });
  } catch (err) {
    deckStyleVerdict = {
      message: "the namespace is unreachable too",
      data: {
        failedAt,
        error: errorText(err),
        meaning: "the whole customXmlParts surface is not answering on this host, not one call in it",
      },
    };
    trace("deck-style", deckStyleVerdict.message, deckStyleVerdict.data);
  }
}

/**
 * Spend the bad first custom-XML call on purpose, before anything needs one. Measured over seven real-host rounds: the first
 * `customXmlParts` call after a pane loads fails and the second works. Retrying inside the read does not help: the retry spent
 * the good second call and the diagnostic probe, now third, failed too. So one cheap `getCount` is thrown away here, which makes
 * the real read the second call. It cannot throw (failing is what it is for).
 */
export async function warmCustomXmlSurface(): Promise<void> {
  if (!supports("1.7")) return;
  try {
    await ppRun(async (context) => {
      const parts = (
        context.presentation as unknown as {
          customXmlParts: { getByNamespace(ns: string): { getCount(): { value: number } } };
        }
      ).customXmlParts;
      parts.getByNamespace(DECK_STYLE_NS).getCount();
      await boundedSync(context, "warming the custom XML surface", deckStyleTimeoutMs());
    });
  } catch {
    /* expected: this call exists to be the one that fails */
  }
}

/**
 * The same read, saying WHY it came back with nothing, so a failed read is not reported as "this deck carries no style".
 * `unreadable` covers a throw or a timeout; a host below 1.7 is `unsupported`, not unreadable (that deck genuinely carries none).
 *
 * A deck holding two parts reads as carrying NONE and nothing here can tell it from an unbranded deck: `getOnlyItemOrNullObject`
 * returns null unless there is exactly one item (`@types/office-js`; it is `getOnlyItem` that throws). `writeDeckStyle` keeps
 * that state from arising.
 */
export async function readDeckStyleWithReason(): Promise<{
  style: DeckStyle | null;
  unreadable: boolean;
  /** True on a host below PowerPoint API 1.7, which cannot hold or read a style: that is no absence either. */
  unsupported?: boolean;
}> {
  if (!supports("1.7")) return { style: null, unreadable: false, unsupported: true };
  // A save still on its way is what the person expects to read back.
  await lastWrite;
  // One attempt, no retry: measured, a retry inside the read made the failure worse (the probe after it failed as well, and a
  // person waited two budgets). The bad first call is spent by `warmCustomXmlSurface` instead.
  return await attemptDeckStyleRead();
}

async function attemptDeckStyleRead(): Promise<{ style: DeckStyle | null; unreadable: boolean }> {
  try {
    return await ppRun(async (context) => {
      const parts = (
        context.presentation as unknown as {
          customXmlParts: {
            getByNamespace(ns: string): {
              getCount(): { value: number };
              getOnlyItemOrNullObject(): PowerPoint.CustomXmlPart;
            };
          };
        }
      ).customXmlParts;
      const scoped = parts.getByNamespace(DECK_STYLE_NS);
      // Count first, and never ask for the only item of an EMPTY collection: measured, `getCount()` answers `0` and then
      // `getOnlyItemOrNullObject` / `load` / `getXml` never returns, and every unbranded deck is in that state. More than one
      // part also reads as no style, settled here by the count.
      const count = scoped.getCount();
      await boundedSync(context, "counting the deck's style parts", deckStyleTimeoutMs());
      // Success is recorded too: the probe writes only on failure, so an empty `deck-style` scope could mean either.
      deckStyleVerdict = {
        message: "the deck-style read answered",
        data: { parts: count.value, at: "counting the deck's style parts" },
      };
      if (count.value !== 1) return { style: null, unreadable: false };
      const part = scoped.getOnlyItemOrNullObject();
      part.load("id");
      const xml = part.getXml();
      await boundedSync(context, "reading the deck's style", deckStyleTimeoutMs());
      if ((part as unknown as { isNullObject?: boolean }).isNullObject) return { style: null, unreadable: false };
      return { style: styleFromXml(xml.value), unreadable: false };
    });
  } catch (err) {
    // A deck with several parts does not land here (the count reads it as no style; picking one is not ours to do). A refused or
    // timed-out read does. `boundedSync` puts the failed operation in the message as `at=<what>`; anything else is passed on.
    const at = /at=([^|]+)/.exec(errorText(err))?.[1]?.trim() ?? errorText(err).slice(0, 80);
    await probeWhyDeckStyleFailed(at);
    return { style: null, unreadable: true };
  }
}

/**
 * Write this deck's style, or clear it when handed nothing. Replaces the existing part rather than adding a second, since the
 * read answers no style for a collection holding anything but one part. False when the host is below 1.7 or refuses the write.
 */
export async function writeDeckStyle(style: DeckStyle | null): Promise<boolean> {
  return (await writeDeckStyleWithReason(style)).saved;
}

/** `writeDeckStyle`, saying which kind of "no" it was: a host that cannot hold a style, one that would not take this write, or one that did not answer it. */
export function writeDeckStyleWithReason(style: DeckStyle | null): Promise<StyleWrite> {
  const run = lastWrite.then(() => replaceDeckStyle(style));
  lastWrite = run;
  return run;
}

type StyleWrite = { saved: boolean; unsupported?: boolean; unanswered?: boolean };

/**
 * The write before this one, which the next waits for: each replaces the parts it read, and two that read the same ones would both
 * add theirs and leave two, which read as no style. (`replaceDeckStyle` never rejects.)
 */
let lastWrite: Promise<unknown> = Promise.resolve();

async function replaceDeckStyle(style: DeckStyle | null): Promise<StyleWrite> {
  if (!supports("1.7")) return { saved: false, unsupported: true };
  let sent = false;
  try {
    const saved = await ppRun(async (context) => {
      const parts = (
        context.presentation as unknown as {
          customXmlParts: {
            getByNamespace(ns: string): { items: PowerPoint.CustomXmlPart[]; load(p: string): void };
            add(xml: string): PowerPoint.CustomXmlPart;
          };
        }
      ).customXmlParts;
      const scoped = parts.getByNamespace(DECK_STYLE_NS);
      scoped.load("items/id");
      await boundedSync(context, "reading the deck's style parts", READBACK_TIMEOUT_MS);
      // Every old part is deleted, not just the first (two parts read as no style). The new part is queued BEFORE the deletes in
      // the same sync: the host stops at the first command it refuses, so a refused add leaves the old style in place. The old
      // list is copied first because a host that keeps `items` live would otherwise include the new part.
      const old = [...scoped.items];
      if (!isEmptyStyle(style)) parts.add(styleToXml(style as DeckStyle));
      for (const p of old) p.delete();
      sent = true;
      await boundedSync(context, "writing the deck's style", READBACK_TIMEOUT_MS);
      return true;
    });
    return { saved };
  } catch (err) {
    // A write that never answered may have landed.
    return { saved: false, ...(sent && isTimeout(err) ? { unanswered: true } : {}) };
  }
}

/**
 * The presentation's theme accent colors (Accent1-6) from the selected slide's color scheme, as lowercase `#rrggbb`. Needs
 * PowerPointApi 1.10; null on older hosts, with fewer than three colors, or when the host does not answer.
 */
export async function loadThemePalette(): Promise<string[] | null> {
  try {
    return await boundedRun(
      "reading the deck's theme colours",
      async (context) => {
        const slide = context.presentation.getSelectedSlides().getItemAt(0);
        const scheme = (slide as unknown as { themeColorScheme: { getThemeColor(c: string): { value: string } } })
          .themeColorScheme;
        const accents = ["Accent1", "Accent2", "Accent3", "Accent4", "Accent5", "Accent6"].map((a) =>
          scheme.getThemeColor(a),
        );
        await context.sync();
        const palette = accents
          .map((r) => r.value)
          .filter(Boolean)
          .map((c) => (c.startsWith("#") ? c : `#${c}`).toLowerCase());
        return palette.length >= 3 ? palette : null;
      },
      SELECTION_TIMEOUT_MS,
    );
  } catch {
    return null; // no selection, a host below PowerPointApi 1.10, or one that did not answer
  }
}
