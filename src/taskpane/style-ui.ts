import { isEmptyStyle, normalizeDeckStyle } from "../core/deck-style";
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

/**
 * The style buttons: export / import the corporate style file as JSON, and move
 * a style between the browser and the deck (a deck carries its own, so it
 * travels with the file). What the style MEANS lives in `core/deck-style.ts`;
 * what is in force lives in `pane-state.ts` (`styleSources`).
 */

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

/** A chart opened with a style of its own, or given a palette in the pane, keeps those fields (`mergedStyle`), so a change of style shows nothing of them on it: said, or the note reads as untrue. `status` is the note's own: a sentence added to a refusal leaves it one. */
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

/** The key the style was stored under before the rename (`pane-state.ts` still reads it through). */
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
    // A style is one object. A list passed every check below (it has no `kind`),
    // was stored, and was spread into every chart from then on as style
    // {"0": {…the whole batch…}}: the box also takes Insert batch's list.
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
    // Refused BEFORE it is kept or stored. `"palette": null` is what a serialiser
    // writes for a palette it does not have, and it is not "no palette": it
    // overwrites the default one in every config this style is merged into, and
    // every chart then died on `null.length` — "Could not render" on every
    // preview, written to storage and so still there after a reload, behind a
    // green "Style imported". Leaving the key out is the way to say none.
    if (parsed.palette === null) throw new Error('"palette" is null — list its colours, or leave "palette" out');
    // And a palette that is not a list is no palette to the charts (see the
    // engine's `dropPaletteThatIsNoList`), so "Style imported" would be untrue.
    // `"Blues"`, the dropdown's own name for one, is the likely slip.
    if (parsed.palette !== undefined && !Array.isArray(parsed.palette))
      throw new Error('"palette" is a list of colours, like ["#1c5cab", "#7fb2e5"]');
    // EACH FIELD ON ITS OWN. A palette of numbers, a colour that is not one and a font size
    // of "big" or 1e9 used to be stored under "Style imported" and then reached every
    // chart as something it could not read. The unusable ones are left out and named;
    // a style with nothing usable in it is refused like any other bad file.
    const { style: usable, dropped, rejected, trimmed } = checkStyleFields(parsed);
    const named = (keys: string[]) =>
      keys.join(", ") + (rejected.length > 0 ? " (not a colour: " + rejected.slice(0, 5).join(", ") + ")" : "");
    if (dropped.length > 0 && Object.keys(usable).length === 0)
      throw new Error(
        named(dropped) +
          " could not be used — a palette is a list of colours, a font size a number of points (1 to 400)",
      );
    // Nothing dropped and nothing kept: the file had no style field at all (`{}`, or only keys that are not one of
    // the ten), and "Style imported" over it replaced the stored style with an empty one.
    if (Object.keys(usable).length === 0)
      throw new Error("it has no style field in it — a style has palette, fontSize, text, background and so on");
    // STORED FIRST, KEPT AFTER. Kept first, a browser that refused the write
    // (site data blocked in the Office frame, or storage full) was told in red
    // that the import failed, while every chart made for the rest of the session
    // carried the style and none after a reload did.
    localStorage.setItem(STYLE_KEY, JSON.stringify(usable));
    styleSources.file = usable;
    // An import is an explicit act by the person at the pane, so it wins over
    // the deck's style for this session — otherwise the deck would silently
    // undo what they just did, on the very chart they are looking at. "Use deck
    // style" is the way back, which is why the flip needs no confirmation.
    styleSources.prefer = "mine";
    syncRemoveButton();
    renderPreview();
    if (dropped.length > 0) {
      note("Style imported without {keys}, which could not be used — applied to every chart from this pane.", "ok", {
        keys: named(dropped),
      });
      // Both said: a style with an unusable field AND a palette past the limit was told as the first only.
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
          font: font.slice(0, 40),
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
    // What the pane is DRAWING with, which since decks carry their own style is
    // not always the browser's copy. Exporting the copy while the preview shows
    // the deck's would hand the user a file that does not describe what they can
    // see — and this is the text they are about to send a colleague.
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

  /**
   * Put the style in force into the DECK, where it travels with the file.
   *
   * Writes what the pane is actually drawing with — the resolved style, not the
   * browser's copy — because the button is beside a preview and what it saves has
   * to be what the user can see. On a host below PowerPointApi 1.7 the write
   * cannot happen at all, and the note says which of the two it was: a style
   * nobody stored and a style stored somewhere invisible fail the same way from
   * the outside, and only one of them is worth retrying.
   */
  $("style-to-deck").addEventListener("click", async () => {
    const style = styleInForce();
    // NOTHING IN FORCE IS NOTHING TO SAVE, NOT A STYLE TO SAVE AS NOTHING. This
    // wrote `null`, which deletes every part of the deck's style. The resolved
    // style is the deck's whenever the pane knows one, so it is only ever empty
    // when the pane does not: its read failed, or has not answered yet (it is fired
    // and forgotten, and has hung for 10s and 90s on the web host). A null write
    // could only erase a style the pane could not see, under "Style saved".
    if (isEmptyStyle(style)) {
      note("Nothing to save — no style is in force in this pane. Import one first.", "err");
      return;
    }
    // WHAT THE DECK HOLDS, which is less than a browser style can carry: palette,
    // fonts, negative and neutral (see `normalizeDeckStyle`). A style with none of
    // those would have replaced the deck's own with an empty one, under "saved".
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
      note("Could not save the style into this deck. Try again.", "err");
      await believeTheDeck();
      return;
    }
    // And the pane draws with what was saved. It kept the whole style in force, so
    // the session exported keys the deck did not hold, and a reload, where the
    // deck wins, changed the person's charts without a word.
    styleSources.deck = held;
    styleSources.prefer = "deck";
    // Drawn, not rendered: saving is not an edit of the chart that is open, and
    // renderPreview would arm Auto-update to push it.
    // A deck holds a shorter palette than an import does: the colours past its limit are not saved, and the charts now use what was.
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
  });

  syncHostOnlyButtons();

  /** Go back to whatever the deck says, after an import switched to the browser's copy. */
  $("style-from-deck").addEventListener("click", async () => {
    const { style, unreadable, unsupported } = await readDeckStyleWithReason();
    // A host below API 1.7 cannot say what the deck carries, so "carries no style" would be a claim it never checked.
    if (unsupported) {
      note("This host cannot read a deck style (needs PowerPoint API 1.7).", "err");
      return;
    }
    // A READ THAT FAILED IS NOT AN ABSENCE. This said "This deck carries no style"
    // whenever the read came back empty for ANY reason, and round 089 caught the
    // reason that makes it a lie: `reading the deck's style` hung for the full 90s
    // on the real host. Telling someone their deck is unbranded — and switching
    // them to the browser's style — on the strength of a timeout is the same
    // mistake as reading an unreadable deck scan as "these slides are new".
    if (unreadable) {
      note("Could not read this deck's style — leaving yours in place. Try again.", "err");
      return;
    }
    styleSources.deck = style;
    styleSources.prefer = "deck";
    renderPreview();
    note(styleSources.deck ? "Using this deck's own style." : "This deck carries no style — using yours.", "ok");
    sayAnOpenChartKeepsItsOwn();
  });
}
