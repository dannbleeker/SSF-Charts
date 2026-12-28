import { isEmptyStyle, normalizeDeckStyle } from "../core/deck-style";
import { clipDeckText } from "../core/deck-text";
import { readDeckStyleWithReason, writeDeckStyleWithReason } from "../render/powerpoint";
import { $ } from "./dom";
import { keepFocusWhile } from "./focus";
import { noteAboutBox, putInJsonBox, readJsonBox } from "./json-box";
import { syncHostOnlyButtons } from "./host-buttons";
import { namedPalette, STYLE_KEY, state, styleInForce, styleSources, type StyleFile } from "./pane-state";
import { drawPreview, renderPreview } from "./preview";
import { appendToNote, note } from "./status";
import { t } from "./i18n";
import { checkStyleFields, MAX_PALETTE, STYLE_KEYS } from "./style-check";

/** The style buttons: export / import the corporate style file as JSON, and move a style between the browser and the deck. */

/**
 * Show "Remove style" only while the browser holds a style of the person's own (`styleSources.file`): with none, there is
 * nothing for it to remove. It is the button that has focus when it goes, so focus moves to "Import style" beside it.
 */
function syncRemoveButton(): void {
  const btn = $("style-remove");
  const hidden = isEmptyStyle(styleSources.file);
  if (btn.hidden !== hidden)
    keepFocusWhile(btn, () => {
      btn.hidden = hidden;
    }, [$("style-import")]);
}

/** A chart open with a style of its own, or given a palette in the pane, keeps those fields (`mergedStyle`), so a change of style shows nothing of them on it: said, or the note reads as untrue. `status` is the note's own. */
function sayAnOpenChartKeepsItsOwn(status: "ok" | "err" = "ok"): void {
  const has: readonly string[] = [
    ...Object.keys(state.style ?? {}),
    ...(state.paletteName !== "Default" && !(state.paletteName === "Theme" && !styleSources.theme) ? ["palette"] : []),
  ];
  const own = STYLE_KEYS.filter((k) => has.includes(k));
  if (own.length > 0)
    appendToNote(t("The chart that is open keeps its own {fields}.", { fields: own.join(", ") }), status);
}

function wireRemoveButton(): void {
  $("style-remove").addEventListener("click", removeImportedStyle);
  syncRemoveButton();
}

/** The storage key the style had before the rename; removed along with the current one. */
const OLD_STYLE_KEY = "powerchart-style";

/**
 * Forget the style imported in this browser. It goes from the browser's storage (under both keys the pane reads) and from
 * the pane, and the deck's own style is never touched: that one travels with the file and has its own buttons.
 * A browser that will not delete (storage blocked) still lets the pane drop its copy for this session, and the note says
 * the stored one comes back, because it does.
 */
function removeImportedStyle(): void {
  let refused: string | undefined;
  try {
    localStorage.removeItem(STYLE_KEY);
    localStorage.removeItem(OLD_STYLE_KEY);
  } catch (err) {
    refused = err instanceof Error ? err.message : String(err);
  }
  styleSources.file = {};
  // Nothing of the person's own is left to prefer: the deck's style, if it has one, is what draws.
  styleSources.prefer = "deck";
  syncRemoveButton();
  renderPreview();
  const now = isEmptyStyle(styleSources.deck) ? t("the default style") : t("this deck's own style");
  if (refused === undefined) note("Imported style removed — charts now use {now}.", "ok", { now });
  else
    note(
      "Imported style removed for now, but this browser would not delete the stored copy ({error}) — it comes back when the pane reloads. Charts use {now} meanwhile.",
      "err",
      { error: refused, now },
    );
  sayAnOpenChartKeepsItsOwn(refused === undefined ? "ok" : "err");
}

/**
 * The Import style button: read the JSON box as a style file, keep what the charts can use of it and say so, or refuse it and say why.
 * Refused before anything is stored; `{}` (what Export writes for the default style) has its own sentence and is no failure.
 */
function importStyleFromBox(): void {
  try {
    const parsed = JSON.parse(readJsonBox());
    // A style is one object. A list has no `kind`, so it passed every check below, was stored, and was spread into every chart as
    // style {"0": …} (the box also takes Insert batch's list).
    if (Array.isArray(parsed)) throw new Error("that is a list of charts — use Insert batch instead");
    if (!parsed || typeof parsed !== "object") throw new Error('a style is an object, like {"palette": ["#1c5cab"]}');
    // A chart config has a kind, or at least the data every chart has (a config with no kind is accepted as a chart).
    if (parsed.kind || parsed.data !== undefined) throw new Error("that is a chart config — use Import instead");
    // `{}` is what Export writes for the default style, so it is a style, not a mistake: said as what it is, and not as a failure.
    if (Object.keys(parsed).length === 0) {
      note(
        "Nothing to import — {} is the default style, which every chart already uses. Add palette, fontSize, text or background to change it.",
        "err",
      );
      noteAboutBox(
        "Nothing to import — {} is the default style, which every chart already uses. Add palette, fontSize, text or background to change it.",
      );
      return;
    }
    // Refused BEFORE it is kept or stored. `"palette": null` overwrites the default palette in every config the style is merged into,
    // and every chart then dies on `null.length`, and still does after a reload. Leaving the key out is the way to say none.
    if (parsed.palette === null) throw new Error('"palette" is null — list its colours, or leave "palette" out');
    // A palette that is not a list is no palette to the charts (see the engine's `authoredStyle`); `"Blues"`, the
    // dropdown's own name for one, is the likely slip.
    if (parsed.palette !== undefined && !Array.isArray(parsed.palette))
      throw new Error('"palette" is a list of colours, like ["#1c5cab", "#7fb2e5"]');
    // EACH FIELD ON ITS OWN: the unusable ones are left out and named, and a style with nothing usable in it is refused like any
    // other bad file.
    const { style: usable, dropped, rejected, trimmed } = checkStyleFields(parsed);
    const named = (keys: string[]) =>
      keys.join(", ") + (rejected.length > 0 ? " (not a colour: " + rejected.slice(0, 5).join(", ") + ")" : "");
    if (dropped.length > 0 && Object.keys(usable).length === 0)
      throw new Error(
        named(dropped) +
          " could not be used — a palette is a list of colours, a font size a number of points (2 to 400)",
      );
    // Nothing dropped and nothing kept: the file had no style field at all (`{}`, or only keys that are not style keys).
    if (Object.keys(usable).length === 0)
      throw new Error("it has no style field in it — a style has palette, fontSize, text, background and so on");
    // STORED FIRST, KEPT AFTER: a browser that refuses the write (site data blocked in the Office frame, or storage full) must report
    // the import failed, not leave every chart of the session carrying a style that is gone after a reload.
    localStorage.setItem(STYLE_KEY, JSON.stringify(usable));
    styleSources.file = usable;
    // An import is an explicit act at the pane, so it wins over the deck's style for this session; "Use deck style" is the way back,
    // which is why the flip needs no confirmation.
    styleSources.prefer = "mine";
    syncRemoveButton();
    renderPreview();
    if (dropped.length > 0) {
      note("Style imported without {keys}, which could not be used — applied to every chart from this pane.", "ok", {
        keys: named(dropped),
      });
      // Both said: a style with an unusable field AND a palette past the limit.
      if (trimmed > 0)
        appendToNote(
          t("Its palette of {n} colours was cut to the first {max}.", { n: String(trimmed), max: String(MAX_PALETTE) }),
          "ok",
        );
    } else if (trimmed > 0)
      note(
        "Style imported — its palette of {n} colours was cut to the first {max}, applied to every chart from this pane.",
        "ok",
        {
          n: String(trimmed),
          max: String(MAX_PALETTE),
        },
      );
    else note("Style imported — applied to every chart from this pane.", "ok");
    sayAnOpenChartKeepsItsOwn();
    // A font is stored and read back, but no renderer draws with it: labels are measured with Segoe UI, so another font would break every fit.
    const font = usable.fontFamily;
    if (
      typeof font === "string" &&
      font
        .split(",")[0]
        .trim()
        .replace(/^["']|["']$/g, "")
        .toLowerCase() !== "segoe ui"
    )
      appendToNote(
        t("Its font, {font}, was not used: charts keep Segoe UI, because they are measured with it.", {
          font: clipDeckText(font, 40),
        }),
        "ok",
      );
  } catch (err) {
    note("Style import failed: {error}", "err", { error: err instanceof Error ? err.message : String(err) });
    noteAboutBox("Style import failed: {error}");
  }
}

/**
 * After a save the host refused, the deck may hold the old style, none, or the new one: the pane takes what a read says rather than keep
 * claiming the style it last knew. A read that does not answer leaves things as they are, and the note stands.
 */
async function believeTheDeck(): Promise<void> {
  const { style, unreadable, unsupported } = await readDeckStyleWithReason();
  if (unreadable || unsupported) return;
  styleSources.deck = style;
  drawPreview();
}

/** Wire the style buttons, and disable the deck ones off PowerPoint. Called once, at boot. */
export function wireStyleButtons(): void {
  $("style-export").addEventListener("click", () => {
    // What the pane is DRAWING with, which is not always the browser's copy: the file must describe what the user sees, since they
    // are about to send it on.
    const current: StyleFile = { ...styleInForce() };
    if (state.paletteName === "Theme" && styleSources.theme) current.palette = styleSources.theme;
    else if (state.paletteName !== "Default") current.palette = namedPalette(state.paletteName);
    // One note: the success sentence, and that it replaced the person's own text if it did.
    if (putInJsonBox(JSON.stringify(current, null, 2))) {
      note("Style exported — share the JSON as your corporate style file. It replaced what was in the JSON box.", "ok");
      noteAboutBox(
        "Style exported — share the JSON as your corporate style file. It replaced what was in the JSON box.",
      );
    } else {
      note("Style exported — share the JSON as your corporate style file.", "ok");
      noteAboutBox("Style exported — share the JSON as your corporate style file.");
    }
  });

  wireRemoveButton();

  $("style-import").addEventListener("click", importStyleFromBox);

  syncHostOnlyButtons();
}

/** The style in force and the browser's own at the press: one imported while the button waits for its turn is the later wish. */
export const stylesAtPress = () => ({ style: styleInForce(), file: styleSources.file });

/**
 * Put `style`, the one in force at the press, into the DECK, where it travels with the file. Writes the resolved style the pane is drawing with, not the
 * browser's copy. Below PowerPointApi 1.7 the write cannot happen, and the note says whether it was that or a refused save, since
 * only the second is worth retrying.
 */
export async function saveStyleToDeck({ style, file }: ReturnType<typeof stylesAtPress>): Promise<void> {
  // Nothing in force is nothing to save: a `null` write would delete every part of the deck's style. The resolved style is the
  // deck's whenever the pane knows one, so it is empty only when the pane's read failed or has not answered (it is fired and
  // forgotten, and has hung on the web host).
  if (isEmptyStyle(style)) {
    note("Nothing to save — no style is in force in this pane. Import one first.", "err");
    return;
  }
  // What the deck holds is less than a browser style can carry (palette, fonts, negative and neutral: `normalizeDeckStyle`); a
  // style with none of those would replace the deck's own with an empty one.
  const held = normalizeDeckStyle(style);
  const dropped = Object.keys(style).filter((k) => !(k in held));
  if (isEmptyStyle(held)) {
    note(
      "Nothing to save — a deck style holds a palette, fonts and the negative and neutral colours, and the style in force has none of them.",
      "err",
    );
    return;
  }
  const saved = await writeDeckStyleWithReason(held);
  if (saved.unsupported) {
    note("This host cannot store a deck style (needs PowerPoint API 1.7).", "err");
    return;
  }
  if (!saved.saved) {
    note(
      saved.unanswered
        ? "PowerPoint did not confirm that the style was saved into this deck. Save it again to be sure."
        : "Could not save the style into this deck. Try again.",
      "err",
    );
    await believeTheDeck();
    return;
  }
  // The pane then draws with what was saved: it kept the whole style in force, so a reload (where the deck wins) would change the
  // person's charts without a word.
  styleSources.deck = held;
  if (styleSources.file === file) styleSources.prefer = "deck";
  // Drawn, not rendered: saving is not an edit of the open chart, and `renderPreview` would arm Auto-update to push it. A deck holds
  // a shorter palette than an import does: the colours past its limit are not saved, and the charts now use what was.
  const cutFrom = style.palette?.length ?? 0;
  const cutTo = held.palette?.length ?? 0;
  if (dropped.length || cutFrom > cutTo) drawPreview();
  if (dropped.length)
    note(
      "Style saved into this deck — it travels with the file. A deck style cannot hold {keys}, so they are left out.",
      "ok",
      {
        keys: dropped.join(", "),
      },
    );
  else note("Style saved into this deck — it travels with the file.", "ok");
  if (cutFrom > cutTo)
    appendToNote(
      t("Its palette of {n} colours was cut to the first {max}, which is what a deck style holds.", {
        n: String(cutFrom),
        max: String(cutTo),
      }),
      "ok",
    );
}

/** Go back to whatever the deck says, after an import switched to the browser's copy. */
export async function takeStyleFromDeck({ file }: ReturnType<typeof stylesAtPress>): Promise<void> {
  const { style, unreadable, unsupported } = await readDeckStyleWithReason();
  // A host below API 1.7 cannot say what the deck carries, so "carries no style" would be a claim it never checked.
  if (unsupported) {
    note("This host cannot read a deck style (needs PowerPoint API 1.7).", "err");
    return;
  }
  // A READ THAT FAILED IS NOT AN ABSENCE: the read hung for 90 s on the real host, and "carries no style" on a timeout would
  // switch the person to the browser's style on a false claim.
  if (unreadable) {
    note("Could not read this deck's style — leaving yours in place. Try again.", "err");
    return;
  }
  styleSources.deck = style;
  if (styleSources.file !== file) return;
  styleSources.prefer = "deck";
  renderPreview();
  note(styleSources.deck ? "Using this deck's own style." : "This deck carries no style — using yours.", "ok");
  sayAnOpenChartKeepsItsOwn();
}
