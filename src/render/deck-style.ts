/**
 * The deck's saved style: reading it with the reason it failed, and writing it; the theme palette.
 */
import { DECK_STYLE_NS, type DeckStyle, isEmptyStyle, styleFromXml, styleToXml } from "../core/deck-style";
import { trace } from "../core/trace";
import { errorText } from "./office-error-text";
import { ppRun } from "./host-run";
import { boundedRun, boundedSync } from "./host-deadline";
import { deckStyleTimeoutMs, READBACK_TIMEOUT_MS, SELECTION_TIMEOUT_MS } from "./host-timing";
import { supports } from "./host-support";

/**
 * The style this DECK carries, or null when it carries none.
 *
 * The style file otherwise lives in `localStorage`, which follows the browser
 * rather than the presentation — so a branded deck sent to a colleague drew
 * with their defaults, and every chart they added drifted further. A
 * presentation-scoped custom XML part travels with the file, which is what the
 * sharing case needs and what a shape tag cannot do at deck scope.
 *
 * Requires PowerPointApi 1.7 (`customXmlParts`). Returns null on an older host,
 * on a deck with no part of ours, and on any refusal — every caller treats null
 * as "this deck says nothing", which leaves the user's own style in force. It
 * never throws: a style is a preference, and losing one must not stop a draw.
 */
export async function readDeckStyle(): Promise<DeckStyle | null> {
  return (await readDeckStyleWithReason()).style;
}

/** What the last failed deck-style read concluded; see `replayDeckStyleVerdict`. */
let deckStyleVerdict: { message: string; data: Record<string, unknown> } | null = null;

/**
 * What the deck-style read last concluded, replayed when a round begins.
 *
 * THE READ HAPPENS BEFORE THE ROUND DOES. It fires from `Office.onReady`, and
 * once its budget dropped from 90s to 10s its failure — and this probe's whole
 * answer — landed during the driver's setup, BEFORE tracing is on. Round 091 is
 * the proof: not one deck-style line in 529 entries, on a build where the probe
 * exists, and the staked prediction came back `undetermined  neither line
 * appeared`.
 *
 * That is a fix making its own subject invisible, which is worth more care than
 * the fix was. So the conclusion is remembered and re-emitted verbatim at round
 * start, where the archive can see it and the ledger can judge it.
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
 * ONE CHEAPER QUESTION, asked only once the real read has already failed.
 *
 * Rounds 089 and 090 both show `reading the deck's style` using its whole budget
 * and never answering, and the round file cannot say WHICH part of it hung: the
 * namespace lookup, `getOnlyItemOrNullObject`, the `load`, and `getXml` are all
 * queued into ONE batch, so one sync covers all four and the trace can only
 * report the sync.
 *
 * `getCount()` on the same scoped collection needs the namespace lookup and
 * nothing else. So:
 *
 *   it answers    -> the collection is reachable and the fault is in
 *                    getOnlyItemOrNullObject / load / getXml
 *   it also hangs -> the whole customXmlParts surface is unreachable here, and
 *                    #583 cannot work on this host at all
 *
 * Either way the next round decides it, which two rounds so far could not.
 *
 * Costs nothing on a healthy pane: it runs only after a failure, on its own
 * short budget, and it can never throw out of here — a diagnostic that breaks
 * the path it is diagnosing is worse than no diagnostic.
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
          // WHICH CALL, READ OFF THE FAILURE — not asserted. This field used to
          // be the fixed string "getOnlyItemOrNullObject/load/getXml is what
          // hung". That was true while the read was ONE batch, and became a LIE
          // the moment the read gained a `getCount` of its own: round 098 still
          // printed it on a build where the count runs first, so the sentence no
          // longer described anything the instrument had observed.
          //
          // A conclusion hardcoded into an instrument is not evidence, and this
          // one was mine.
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
 * Spend the bad first custom-XML call, on purpose, before anything needs one.
 *
 * SEVEN ROUNDS SAY THE FIRST `customXmlParts` CALL AFTER A PANE LOADS FAILS AND
 * THE SECOND WORKS. The diagnostic probe is the proof and always has been: it is
 * the SECOND call, in a fresh context, and it has answered on every round it ran
 * — including round 104, where the read failed at `counting the deck's style
 * parts` and the probe counted the same namespace successfully moments later.
 *
 * The obvious fix — retry inside the read — was tried in #602 and the rounds
 * took it back in #603: two rounds either side of that commit, and the probe
 * went from answering every time to failing. The read's own retry SPENT the good
 * second call and left the probe third.
 *
 * So the bad call is spent here instead, where nothing is waiting on the answer
 * and nothing else is measuring it. One cheap `getCount` whose result is thrown
 * away, before the real read is issued — which makes the real read the second
 * call, the one this host answers.
 *
 * It cannot throw: failing is what it is FOR. On a host without the bug it costs
 * one cheap count at pane load and changes nothing else.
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
    /* EXPECTED. This call exists to be the one that fails. */
  }
}

/**
 * The same read, saying WHY it came back with nothing.
 *
 * `null` meant three different things and one of them is a lie. A deck that
 * carries no style, a host too old to store one, and a read that FAILED all
 * arrived as the same value — and `style-from-deck` awaits this, so a failed
 * read told the user "This deck carries no style — using yours" about a deck
 * that may well carry one.
 *
 * ROUND 089 IS WHY THIS EXISTS, on the day #583 merged: `reading the deck's
 * style` hung for the full 90s budget on the real host — a trace signature never
 * seen in the 64 rounds before it. The host was NOT wedged: it answered
 * `listing the deck's slides` in 44ms, 89 seconds into this call's own wait.
 * One call stuck, the host fine — see `stallShape`. The pane-load caller is
 * fired and forgotten and was unharmed; the button would have reported an
 * absence it had not established.
 *
 * `unreadable` covers the throw and the timeout. A host too old to have the API
 * is NOT unreadable — that deck genuinely carries no style, and saying so is
 * accurate rather than evasive.
 *
 * IT DOES NOT COVER A DECK HOLDING TWO PARTS, and this comment claimed it did
 * for one day. `@types/office-js` is explicit that `getOnlyItemOrNullObject`
 * returns null for anything other than exactly one item — it is `getOnlyItem`
 * that raises `GeneralException` on "no items or more than one". So a deck that
 * has somehow accumulated two styles reads here as carrying NONE, quietly, and
 * no branch in this function can tell that apart from an unbranded deck. The
 * test fake used to throw for that case and the claim was written from the fake.
 * `writeDeckStyle` adding one part and deleting every other in the same sync is what keeps the state from arising.
 */
export async function readDeckStyleWithReason(): Promise<{
  style: DeckStyle | null;
  unreadable: boolean;
  /** True on a host below PowerPoint API 1.7, which cannot hold or read a style: that is no absence either. */
  unsupported?: boolean;
}> {
  if (!supports("1.7")) return { style: null, unreadable: false, unsupported: true };
  // TWICE, BECAUSE THE FIRST CUSTOM-XML CALL AFTER A PANE LOADS DOES NOT WORK.
  //
  // Six rounds say so and the diagnostic probe has been demonstrating the cure
  // the whole time without anyone noticing — it opens a FRESH context and asks
  // the same question, and it has answered every single time it ran:
  //
  //   089, 090  first call = getOnlyItemOrNullObject+load+getXml   hung, 90s
  //   096, 097  same                                               hung, 10s
  //   098, 100  first call = getCount (after counting first)       sync resolved,
  //                                                                value NOT loaded
  //   the probe (always the SECOND call)                           answered, always
  //   manual clicks with the pane long up (round 092)              428ms
  //
  // The failure changes shape with whatever the first call happens to be, which
  // is why it read as two different bugs: a hang while the first call was the
  // item read, and `The value of the result object has not been loaded yet` once
  // counting moved to the front. Same fault, different victim.
  //
  // So this is not a timeout to be tuned. It is one bad call at pane start, and
  // the answer is to spend it: attempt, and on any failure attempt once more in
  // a new context. `attemptDeckStyleRead()` is the whole read, so the retry re-runs the
  // count-first guard too.
  // REVERTED 2026-08-20, ON THE EVIDENCE THE RETRY ITSELF PRODUCED.
  //
  // The retry shipped in #602 and the very next pair took it back. Two rounds on
  // each side of that one commit, and nothing else changed:
  //
  //     096-099  pre-retry            probe: the namespace IS reachable
  //     100, 101 count-first, no retry probe: the namespace IS reachable
  //     102, 103 WITH the retry        probe: the namespace is UNREACHABLE too
  //
  // The probe had answered on every round it ever ran — that was the whole
  // evidence for "the second call works" — and it stopped answering the moment
  // the read started making two calls of its own before it. The plain reading is
  // that the read's retry SPENDS the good second call, and the probe, now third,
  // gets the same nothing the first one did. A trace line appearing where none
  // did is one of the two readings this project treats as real, and this one has
  // a pair on each side.
  //
  // So the read attempts ONCE. The retry is not merely "not a cure": on this
  // host it moved the failure from one call to the whole surface, and on the
  // interactive path it made a person wait two budgets instead of one before
  // being told.
  //
  // What survives from #602 is the diagnosis it was built on — the first
  // customXmlParts call after a pane loads is the one that fails — and the
  // instrument honest enough to show the retry backfiring. Spending the bad call
  // is still the right shape; doing it INSIDE this read is not, because the read
  // is what the probe measures. Somewhere earlier in pane start, once, is the
  // version worth trying next.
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
      // COUNT FIRST, AND DO NOT ASK FOR AN ITEM THAT IS NOT THERE.
      //
      // Rounds 096 and 097 — a pair on one build — both recorded the same thing
      // through the failure probe: `getByNamespace(...).getCount()` ANSWERS,
      // reports `parts: 0`, and it is `getOnlyItemOrNullObject` / `load` /
      // `getXml` that then never returns. So the call that hangs on this host is
      // the one asking for the only item of an EMPTY collection — which is the
      // state every unbranded deck is in, i.e. every pane load in the wild.
      //
      // The empty case now never reaches that call. It costs one extra round
      // trip on a deck that DOES carry a style, and buys not hanging on a deck
      // that does not. The old comment argued the other way ("splitting them
      // costs a round trip on every pane load") — correct about the cost, and it
      // was paying it against a call that could hang for the whole budget.
      //
      // More than one part reads as "no style", which is the documented contract
      // for `getOnlyItemOrNullObject` (`@types/office-js`: exactly one item, or
      // null) and now does not depend on it: the count settles it here.
      const count = scoped.getCount();
      await boundedSync(context, "counting the deck's style parts", deckStyleTimeoutMs());
      // SUCCESS IS RECORDED TOO, and it has to be. The probe writes only when
      // the read FAILS, so an empty `deck-style` scope in a round file could mean
      // the read answered — or that it never ran at all. Round 106 landed exactly
      // there: zero entries, the staked claim `held`, and no way to tell a cure
      // from silence.
      //
      // That is this project's own house defect pointed the other way: absence
      // of a failure line read as evidence of success. So the read says when it
      // worked, and the round carries a positive statement instead of a gap.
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
    // A deck holding SEVERAL parts in our namespace does NOT land here: the count above reads it as no style, because picking one is
    // exactly what nothing here should do — two answers to "what is this deck's style" is a question for a person.
    //
    // What lands here is a refused or timed-out read (the timeout rounds 089 and 090 recorded): "we cannot tell you", which is the one
    // thing this used to be unable to say.
    // The operation the bounded sync names, so the probe reports WHICH call
    // failed instead of asserting one. `boundedSync` puts it in the message as
    // `at=<what>`; anything else is passed through verbatim rather than guessed.
    const at = /at=([^|]+)/.exec(errorText(err))?.[1]?.trim() ?? errorText(err).slice(0, 80);
    await probeWhyDeckStyleFailed(at);
    return { style: null, unreadable: true };
  }
}

/**
 * Write this deck's style, or clear it when handed nothing.
 *
 * Replaces the existing part rather than adding a second, because the read above
 * counts the parts and answers no style for a collection holding anything but one,
 * and a deck that has quietly accumulated three styles has no style at all.
 *
 * Returns false when the host is below PowerPointApi 1.7 or refuses the write,
 * so the pane can say the deck was not updated rather than implying it was.
 */
export async function writeDeckStyle(style: DeckStyle | null): Promise<boolean> {
  return (await writeDeckStyleWithReason(style)).saved;
}

/** `writeDeckStyle`, saying which kind of "no" it was, as the read does: a host that cannot hold a style, or one that would not take this write. */
export async function writeDeckStyleWithReason(
  style: DeckStyle | null,
): Promise<{ saved: boolean; unsupported?: boolean }> {
  if (!supports("1.7")) return { saved: false, unsupported: true };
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
      // Every one of them, not just the first: a deck that already carries two
      // is a deck the read above cannot answer for, and leaving one behind
      // would keep it that way.
      // The new part is queued BEFORE the deletes, in the same sync: the host stops at the first command it refuses, so a refused add
      // leaves the old style where it was, where delete-then-add left the deck with none.
      // The old parts are taken first: `items` is read again after the add on a host that keeps the list live, and the new part is not to be deleted.
      const old = [...scoped.items];
      if (!isEmptyStyle(style)) parts.add(styleToXml(style as DeckStyle));
      for (const p of old) p.delete();
      await boundedSync(context, "writing the deck's style", READBACK_TIMEOUT_MS);
      return true;
    });
    return { saved };
  } catch {
    return { saved: false };
  }
}

/**
 * Read the presentation's theme accent colors (Accent1-6) from the current
 * slide's color scheme — the deck's actual corporate palette. Requires
 * PowerPointApi 1.10 (ThemeColorScheme); returns null on older hosts.
 */
export async function loadThemePalette(): Promise<string[] | null> {
  try {
    // Bounded, on the selection budget: it reads off the selected slide and is
    // one sync. On bare `ppRun` it had no deadline, so a quiet host left the
    // Use deck theme click with no answer and no feedback.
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
