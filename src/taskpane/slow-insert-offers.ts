import { offerSentence } from "../core/insert-cost";
import { $ } from "./dom";
import { focusedOrLastFocused, keepFocusWhile } from "./focus";
import { t } from "./i18n";

/**
 * The two questions an insert can stop to ask, each answered by a button in the
 * pane's own `#slow-offer` box (never a native dialog — see `offerOwnSlide`).
 */

// --- UI wiring ------------------------------------------------------------

/**
 * Open the box for the keyboard: when the question came of a press on the pane's own action bar (Insert, or an item of
 * its ⋯ menu), focus moves to `first` — the box sits BEFORE the action bar in the page, so left on Insert a keyboard
 * user would Tab away from the question instead of into it. A question that opened under someone typing in the
 * datasheet (an auto-update, a wait that outlived the click) leaves focus where it is. Returns the control to give
 * focus back to when the box closes.
 */
function enterOffer(first: HTMLElement): HTMLElement | null {
  const opener = focusedOrLastFocused();
  const fromActionBar = !!opener && !!opener.closest(".action-bar");
  if (fromActionBar) first.focus({ preventScroll: true });
  return opener;
}

/**
 * Take the box down. If focus was inside it, it goes back to the control that opened it, else the Stop button of the
 * run that is waiting, else Insert, else ⋯ — the first that can take it now (Insert is disabled while the run goes
 * on; the guard hands focus to it when the run ends). Focus held anywhere else stays there.
 */
function leaveOffer(box: HTMLElement, opener: HTMLElement | null, hide: () => void): void {
  keepFocusWhile(box, hide, [
    opener,
    document.getElementById("status-stop"),
    document.getElementById("insert"),
    document.getElementById("more-actions"),
  ]);
}

/** Takes down the offer that is open, without answering it; `null` when none is. */
let closeOpenOffer: (() => void) | null = null;

/**
 * Close the offer that is open WITHOUT answering it: the box goes, its buttons
 * are let go of, and the promise it returned is left unresolved for the caller
 * that stopped waiting for it (Stop, see `askUser` in `insert-new-chart.ts`). A promise
 * nobody awaits costs nothing; a box left up over a stopped insert, with buttons
 * that would insert the chart after all, is the defect this is for.
 */
export function dismissOffer(): void {
  closeOpenOffer?.();
}

/**
 * Ask whether to put this chart on its own slide, and wait for the answer.
 *
 * Only reached when the estimate crosses `SLOW_INSERT_MS`. Resolves to
 * `"own-slide"` or `"here"`; there is no third answer, because the user pressed
 * Insert and something has to happen.
 *
 * A PROMISE ROUND A PAIR OF BUTTONS rather than `confirm()`. The pane runs in an
 * Office iframe where a native modal blocks the host as well as the pane, and
 * this is a speed hint — it does not deserve to freeze PowerPoint. Both handlers
 * are removed on the way out so a second slow insert cannot resolve the first
 * one's promise.
 */
export function offerOwnSlide(
  present: number,
  /**
   * Whether to show the third button.
   *
   * FALSE means "not available", never "not worth it". Two reasons it is
   * withheld: a host that cannot rasterise has no picture to offer, and a chart
   * ALREADY going in as a picture has nothing to switch to — offering it there
   * would be a button that does nothing, on the one screen where the user is
   * being asked to make a decision under time pressure.
   */
  canPicture = false,
): Promise<"own-slide" | "here" | "picture"> {
  const box = $("slow-offer");
  const text = $("slow-offer-text");
  const own = $<HTMLButtonElement>("slow-offer-own");
  const here = $<HTMLButtonElement>("slow-offer-here");
  const picture = $<HTMLButtonElement>("slow-offer-picture");
  // REVEAL, THEN WRITE — `#slow-offer` carries `aria-live="polite"`, and a live
  // region mutated while its own `hidden` still applies is not announced as a
  // change. Same ordering, same reason, as `note()`; the full argument is there.
  picture.hidden = !canPicture;
  box.hidden = false;
  // The wording lives in `insert-cost.ts`, where a test can read what it
  // actually says rather than grep for what it must not. It USED to be fed two
  // durations from `estimateInsertMs` as well; those came out on 2026-09-05
  // because the curve behind them fails out of sample. See BACKLOG item 20.
  text.textContent = offerSentence(present);
  const opener = enterOffer(own);
  return new Promise((resolve) => {
    const release = () => {
      own.removeEventListener("click", onOwn);
      here.removeEventListener("click", onHere);
      picture.removeEventListener("click", onPicture);
      leaveOffer(box, opener, () => {
        box.hidden = true;
      });
      closeOpenOffer = null;
    };
    const done = (choice: "own-slide" | "here" | "picture") => () => {
      release();
      resolve(choice);
    };
    closeOpenOffer = release;
    const onOwn = done("own-slide");
    const onHere = done("here");
    const onPicture = done("picture");
    own.addEventListener("click", onOwn);
    here.addEventListener("click", onHere);
    picture.addEventListener("click", onPicture);
  });
}

/**
 * The question a too-dense chart never got asked.
 *
 * A chart over the web shape budget was rasterised BEFORE anything was put to
 * the user: `chartPicture` runs first, `pricedShapes` collapses to 1, and the
 * own-slide offer then prices a PICTURE — so it does not fire. Explode refuses
 * on the same host and the same predicate. The picture was not the fallback,
 * it was the only reachable outcome, and nobody was asked.
 *
 * There is a real alternative, and it is measured. The same chart built as a
 * one-slide .pptx and handed over in ONE call takes ~280ms, against 46.4s of
 * shape-by-shape drawing whose per-shape cost CLIMBS as the slide fills — 161ms
 * to 784ms across a single 103-shape chart. It keeps `POWERCHART_CONFIG`, so
 * the pane can still edit it, and it draws filled polygons and exact arcs that
 * Office.js cannot. Round 379 settled the one risk that would have killed it:
 * four inserts on a ONE-master deck, `mastersAfter: 1` every time, so a
 * generated slide does not drag its own master into someone's template.
 *
 * WHY THIS ASKS RATHER THAN JUST DOING IT. The user pointed at a slide, and
 * `insertSlidesFromBase64` can only add slides — it can never place shapes on
 * one that already exists. So whatever is chosen, the chart cannot land where
 * they pointed. Moving someone's content to a different slide unasked is a
 * worse surprise than a flat picture, so the choice is theirs.
 *
 * The picture stays the floor: it is what "here" means, what a refusal means,
 * and what every failure below falls back to. That also matches the field —
 * every web-capable competitor ships a picture on purpose, and every
 * native-shapes product is desktop-only.
 *
 * Reuses the slow-offer box. `here` is hidden because for this chart there is
 * no "here, as shapes" — that is the premise — and it is restored on the way
 * out so the other offer is not left with a missing button.
 */
export function offerNativeInsteadOfPicture(shapes: number): Promise<"own-slide" | "picture"> {
  const box = $("slow-offer");
  const text = $("slow-offer-text");
  const own = $<HTMLButtonElement>("slow-offer-own");
  const here = $<HTMLButtonElement>("slow-offer-here");
  const picture = $<HTMLButtonElement>("slow-offer-picture");
  // Reveal, then write — see `offerOwnSlide`, and `note()` for why.
  here.hidden = true;
  picture.hidden = false;
  box.hidden = false;
  text.textContent = t(
    "That chart is {shapes} shapes — too many for PowerPoint on the web to draw onto this slide. It can go on a slide of its own as editable shapes, or stay on this one as a picture.",
    { shapes },
  );
  const opener = enterOffer(own);
  return new Promise((resolve) => {
    const release = () => {
      own.removeEventListener("click", onOwn);
      picture.removeEventListener("click", onPicture);
      leaveOffer(box, opener, () => {
        here.hidden = false;
        box.hidden = true;
      });
      closeOpenOffer = null;
    };
    const done = (choice: "own-slide" | "picture") => () => {
      release();
      resolve(choice);
    };
    closeOpenOffer = release;
    const onOwn = done("own-slide");
    const onPicture = done("picture");
    own.addEventListener("click", onOwn);
    picture.addEventListener("click", onPicture);
  });
}
