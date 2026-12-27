import { offerSentence } from "../core/insert-cost";
import { $ } from "./dom";
import { focusedOrLastFocused, keepFocusWhile } from "./focus";
import { t } from "./i18n";

/** The two questions an insert can stop to ask, each answered by a button in the pane's own `#slow-offer` box (never a native dialog). */

/**
 * Open the box for the keyboard: when the question came of a press on the pane's own action bar (Insert, or an item of its ⋯ menu),
 * focus moves to `first`, because the box sits BEFORE the action bar and a keyboard user left on Insert would Tab away from it. A
 * question that opened under someone typing in the datasheet (an auto-update, a wait that outlived the click) leaves focus where it
 * is. Returns the control to give focus back to when the box closes.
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
 * Close the offer that is open WITHOUT answering it: the box goes and its buttons are let go of, and the promise is left unresolved
 * for the caller that stopped waiting for it (Stop, see `askUser`). A box left up over a stopped insert, with buttons that would
 * insert the chart after all, is what this prevents.
 */
export function dismissOffer(): void {
  closeOpenOffer?.();
}

/**
 * Ask whether to put this chart on its own slide, and wait for the answer. Only reached when the estimate crosses `SLOW_INSERT_MS`.
 * Resolves to `"own-slide"` or `"here"` (or `"picture"` when offered): the user pressed Insert, so something has to happen.
 *
 * A promise round buttons rather than `confirm()`, which would block the host as well as the pane. Both handlers are removed on the
 * way out so a second slow insert cannot resolve the first one's promise.
 */
export function offerOwnSlide(
  present: number,
  /**
   * Whether to show the third button. FALSE means "not available", never "not worth it": a host that cannot rasterise has no picture
   * to offer, and a chart already going in as a picture has nothing to switch to.
   */
  canPicture = false,
): Promise<"own-slide" | "here" | "picture"> {
  const box = $("slow-offer");
  const text = $("slow-offer-text");
  const own = $<HTMLButtonElement>("slow-offer-own");
  const here = $<HTMLButtonElement>("slow-offer-here");
  const picture = $<HTMLButtonElement>("slow-offer-picture");
  // REVEAL, THEN WRITE: `#slow-offer` is `aria-live="polite"`, and a live region mutated while its own `hidden` applies is not
  // announced (as in `note()`).
  picture.hidden = !canPicture;
  box.hidden = false;
  // The wording lives in `insert-cost.ts`, where a test can read what it says.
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
 * The question a too-dense chart would otherwise never be asked. A chart over the web shape budget is rasterised BEFORE anything is
 * put to the user (`chartPicture` runs first and `pricedShapes` collapses to 1), so the own-slide offer never fires.
 *
 * The alternative is the chart built as a one-slide .pptx and handed over in ONE call: far faster than shape-by-shape drawing (whose
 * per-shape cost climbs as the slide fills), it keeps the config tag so the pane can still edit it, and it draws filled polygons and
 * exact arcs that Office.js cannot. On a one-master deck it did not drag a master of its own into the template.
 *
 * It asks rather than just doing it: `insertSlidesFromBase64` can only add slides, never place shapes on an existing one, so the chart
 * cannot land where the user pointed, and moving content to another slide unasked is a worse surprise than a flat picture. The
 * picture stays the floor: it is what "here" means, what a refusal means, and where every failure falls back to.
 *
 * Reuses the slow-offer box. `here` is hidden (for this chart there is no "here, as shapes") and restored on the way out.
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
