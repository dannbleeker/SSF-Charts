import { isImeKey } from "./ime-key";
import { DEFAULT_SIZE } from "../core/chart";
import type { ChartConfig } from "../core/types";
import { applyConfig } from "./apply-config";
import { $ } from "./dom";
import { keepFocusWhile } from "./focus";
import { currentConfig, state } from "./pane-state";
import { refusedShape } from "./export-io";
import { dropNote, note, noteUntilEdit } from "./status";
import { BUILTIN_TEMPLATES } from "./templates";

/**
 * The template picker: starters shipped with the pane and the user's own saved
 * templates, which live in the browser's storage under a name the user types.
 */

// --- Templates & style file ----------------------------------------------------

const TEMPLATES_KEY = "ssf-charts-templates";

/**
 * The keys these two used to have, read once when the new ones are empty.
 *
 * Renamed with the product on 2026-08-27. These hold WORK THE USER DID — saved
 * chart templates and a deck style — so a plain rename would not lose a
 * setting, it would lose their templates, silently, on the first load after an
 * update. The pane would come up looking correct and emptied.
 *
 * Read-through rather than a migration write: the old value is used when the
 * new key is absent, and the next save writes the new key. Nothing is deleted,
 * so a downgrade still finds its data.
 */
const LEGACY_TEMPLATES_KEY = "powerchart-templates";

/** The new key's value, or the old key's if this browser predates the rename. */
function readStored(key: string, legacy: string): string | null {
  try {
    return localStorage.getItem(key) ?? localStorage.getItem(legacy);
  } catch {
    return null;
  }
}

/** Whether the table holds an entry under `name`, whatever it holds: null, 0, "" and false are stored templates too (the build has no `Object.hasOwn`). */
const hasTemplate = (all: Record<string, ChartConfig>, name: string): boolean =>
  Object.prototype.hasOwnProperty.call(all, name);

const isPlainObject = (v: unknown): v is Record<string, unknown> => !!v && typeof v === "object" && !Array.isArray(v);

/**
 * The saved templates, on an object with NO prototype.
 *
 * This table is keyed by whatever the user typed into a name box, which makes
 * it the third in this repo to need the same guard — the notes say to apply it
 * to every one, and this one was missed. Both directions were wrong:
 *
 * - **Writing.** `all[name] = config` is a plain assignment for every name but
 *   one. For `__proto__` it hits the setter inherited from `Object.prototype`
 *   and re-parents the object instead of storing anything. `Object.keys` then
 *   does not see it, `JSON.stringify` does not write it, and the template the
 *   user just saved is gone — with a list that redraws as if nothing happened.
 * - **Reading.** `all[name]` for a name nobody saved — `constructor`,
 *   `toString`, `valueOf` — walks up to `Object.prototype` and hands back a
 *   FUNCTION, which is truthy. Only the picker being built from `Object.keys`
 *   stops that reaching `applyConfig` today, which is an accident rather than
 *   a guard.
 *
 * A null prototype fixes both at the root instead of at each call site: there
 * is no inherited setter to hit and nothing above to walk up to.
 */
function loadTemplates(): Record<string, ChartConfig> {
  const empty = () => Object.create(null) as Record<string, ChartConfig>;
  try {
    // `JSON.parse` creates `__proto__` as an OWN property (it uses
    // CreateDataProperty, not assignment), so a template stored under that name
    // survives the round trip once the target cannot be re-parented.
    const stored: unknown = JSON.parse(readStored(TEMPLATES_KEY, LEGACY_TEMPLATES_KEY) ?? "{}");
    // Only a table of templates is one: stored text would give one phantom template per character and a list one
    // per index, and the next save would write them back. What a single entry holds is not judged here: the
    // picker refuses an entry that is not a chart when it is chosen (see `openTemplate`), and says why.
    return isPlainObject(stored) ? Object.assign(empty(), stored) : empty();
  } catch {
    return empty();
  }
}

function renderTemplateList() {
  const sel = $("template-list") as HTMLSelectElement;
  sel.innerHTML = "<option value=''>— templates —</option>";
  const starters = document.createElement("optgroup");
  starters.label = "Starters";
  for (const t of BUILTIN_TEMPLATES) {
    const opt = document.createElement("option");
    opt.value = `builtin:${t.name}`;
    opt.textContent = t.name;
    starters.appendChild(opt);
  }
  sel.appendChild(starters);
  const names = Object.keys(loadTemplates()).sort();
  if (names.length) {
    const mine = document.createElement("optgroup");
    mine.label = "My templates";
    for (const name of names) {
      const opt = document.createElement("option");
      opt.value = `user:${name}`;
      opt.textContent = name;
      mine.appendChild(opt);
    }
    sel.appendChild(mine);
  }
}

/**
 * Ask for a template name, inline, and wait for the answer.
 *
 * WAS `prompt()`, WHICH THIS PANE MUST NOT CALL. It runs in an Office iframe
 * where a native modal blocks the HOST as well as the pane — the argument
 * `offerOwnSlide` already makes, under "A PROMISE ROUND A PAIR OF BUTTONS
 * rather than `confirm()`". That reasoning was written and this call site was
 * missed: one `prompt()` survived in the file that argues against it, on the
 * one screen a store reviewer is most likely to click.
 *
 * Resolves to a trimmed name, or null when the user backs out. Every handler
 * comes off on the way out, so pressing Save twice cannot leave the first
 * promise pending — the same care `offerOwnSlide` takes, for the same reason.
 */
function askTemplateName(suggested: string): Promise<string | null> {
  const row = $("template-name-row");
  const input = $<HTMLInputElement>("template-name");
  const ok = $<HTMLButtonElement>("template-name-ok");
  const cancel = $<HTMLButtonElement>("template-name-cancel");
  // A second press while the question is open leaves it alone: its listeners and the name typed so far stay as they are.
  if (!row.hidden) {
    input.focus();
    return Promise.resolve(null);
  }
  const NO_NAME = "A template needs a name.";
  input.value = suggested;
  row.hidden = false;
  input.focus();
  input.select();
  return new Promise((resolve) => {
    const done = (value: string | null) => {
      dropNote(NO_NAME);
      ok.removeEventListener("click", onOk);
      cancel.removeEventListener("click", onCancel);
      row.removeEventListener("keydown", onKey);
      // Focus was in the row (the box, Save or Cancel): it goes back to the button that opened it.
      keepFocusWhile(row, () => {
        row.hidden = true;
      }, [$("template-save"), $("template-list")]);
      resolve(value);
    };
    const onOk = () => {
      const name = input.value.trim();
      if (name) return done(name);
      note(NO_NAME, "err");
      input.focus();
    };
    const onCancel = () => done(null);
    // Enter and Escape both answer, because a text box that only takes the
    // mouse is a worse dialog than the native one this replaces.
    //
    // The key is used up here: answering hands focus to "Save as template" while the key is still going down, and
    // a browser then gives the same Enter to the button that has focus now, which opened the row again.
    const onKey = (e: KeyboardEvent) => {
      // The Enter that confirms an IME conversion is the input method's, not an answer to the question.
      if (isImeKey(e)) return;
      // Escape closes the row from its buttons too; Enter on a button is that button's.
      if (e.key !== "Escape" && !(e.key === "Enter" && e.target === input)) return;
      e.preventDefault();
      if (e.key === "Enter") onOk();
      else onCancel();
    };
    ok.addEventListener("click", onOk);
    cancel.addEventListener("click", onCancel);
    row.addEventListener("keydown", onKey);
  });
}

/**
 * Write the template table back, and SAY SO when the browser refuses.
 *
 * The read side of this table has been guarded since it was written —
 * `readStored` and `loadTemplates` both swallow a throwing `localStorage`, and
 * the picture preference two screens away carries the argument in full: "a
 * browser with storage blocked must not take the pane down over a checkbox".
 * Both WRITES were left bare. An Office task pane is a third-party iframe, and
 * in one with site data blocked (or once the origin's quota is full)
 * `setItem` throws: the throw escaped the click handler, `renderTemplateList()`
 * never ran, and Save looked exactly like Save-with-nothing-to-do — the name row
 * closed, the picker did not change, and nothing was said.
 *
 * Louder than the picture preference on purpose. Failing to remember a checkbox
 * is a small loss; a template is the chart the user just built, and a save that
 * silently did not happen is discovered the next time they open the pane.
 */
function storeTemplates(all: Record<string, ChartConfig>, failure: string): boolean {
  try {
    localStorage.setItem(TEMPLATES_KEY, JSON.stringify(all));
    return true;
  } catch (err) {
    note(failure, "err", { error: err instanceof Error ? err.message : String(err) });
    return false;
  }
}

/**
 * Open a stored template as the pane's chart, or REFUSE it and leave the pane as it was.
 *
 * A saved template is whatever the browser's storage holds under that name, so it is as foreign
 * as a pasted JSON: an older build's, a hand edit, a damaged entry. It used to go straight to
 * `applyConfig`, which threw a TypeError out of the picker's change handler for any of them and
 * said nothing. The same two refusals as the JSON box give it now: the shape check first (the
 * words "valid JSON, but not a chart" are the JSON box's own and are kept, so one fault reads
 * one way wherever it comes from), then whatever `applyConfig` still throws, which touches
 * nothing because `stateFromConfig` runs before the pane's state does.
 */
function openTemplate(cfg: ChartConfig): void {
  // A stored null, 0, "" or false: refused in the sentence a chart that will not open gets (the shape check below is for the rest).
  if (!cfg) {
    noteUntilEdit("That template is not a chart this pane can open: {error}", "err", {
      error: `it holds ${JSON.stringify(cfg)}`,
    });
    return;
  }
  if (refusedShape(cfg, cfg)) return;
  try {
    applyConfig({ ...DEFAULT_SIZE, ...cfg }, null, true);
  } catch (err) {
    noteUntilEdit("That template is not a chart this pane can open: {error}", "err", {
      error: err instanceof Error ? err.message : String(err),
    });
  }
}

/**
 * UNDO FOR A DELETE, UNTIL THE NEXT ACTION. A template is the chart the person built, and Delete used to remove it at
 * once with no way back (a confirmation would be a native modal, which the pane must not call, and a second click for
 * every delete is a worse default than a way back). The deleted one is held here and a button next to the picker puts it
 * back; any other click, edit or pick anywhere in the pane ends the offer, so the button is never a stale promise.
 * Keyboard: the button follows the picker's controls in the tab order, and takes focus back to the picker when it goes.
 */
let offered: { name: string; cfg: ChartConfig } | null = null;

function endUndoOffer(): void {
  if (!offered) return;
  offered = null;
  keepFocusWhile(
    $("template-undo-row"),
    () => {
      $("template-undo-row").hidden = true;
    },
    [$("template-list"), $("template-save")],
  );
}

function offerUndo(name: string, cfg: ChartConfig): void {
  offered = { name, cfg };
  $("template-undo-row").hidden = false;
}

function wireUndoOffer(): void {
  $("template-undo").addEventListener("click", () => {
    const back = offered;
    if (!back) return;
    const all = loadTemplates();
    // Saved under the name since, by another pane (in this one any action ends the offer): not ours to overwrite.
    if (hasTemplate(all, back.name)) {
      endUndoOffer();
      renderTemplateList();
      note("A template named “{name}” was saved after the delete, so it was left as it is.", "err", {
        name: back.name,
      });
      return;
    }
    all[back.name] = back.cfg;
    if (
      !storeTemplates(
        all,
        "Couldn't restore that template — this browser is not letting the pane store data ({error}).",
      )
    )
      return;
    endUndoOffer();
    renderTemplateList();
    ($("template-list") as HTMLSelectElement).value = `user:${back.name}`;
    note("Restored template “{name}”.", "none", { name: back.name });
  });
  // Any other action ends the offer. Captured, so a handler that stops the event still counts; a key press alone does not
  // (Tab to the button is how a keyboard user reaches it), but the click, edit or pick it leads to does.
  for (const type of ["click", "input", "change"])
    document.addEventListener(
      type,
      (e) => {
        if (
          offered &&
          !($("template-undo-row").contains(e.target as Node) || (e.target as Element).id === "template-delete")
        )
          endUndoOffer();
      },
      true,
    );
}

/** Wire the save / pick / delete buttons and fill the picker. Called once, at boot. */
export function wireTemplates(): void {
  $("template-save").addEventListener("click", async () => {
    const name = await askTemplateName(state.title || state.kind);
    if (!name) return;
    const all = loadTemplates();
    // A name already in use is REPLACED, which is what saving under it means — but the earlier
    // template is gone for good, so the pane says it happened.
    const replaced = name in all;
    all[name] = currentConfig();
    if (
      !storeTemplates(all, "Couldn't save that template — this browser is not letting the pane store data ({error}).")
    )
      return;
    renderTemplateList();
    note(replaced ? "Replaced template “{name}”." : "Saved template “{name}”.", "none", { name });
  });

  $("template-list").addEventListener("change", () => {
    const picker = $("template-list") as HTMLSelectElement;
    const value = picker.value;
    if (!value) return;
    const sep = value.indexOf(":");
    const [source, name] = [value.slice(0, sep), value.slice(sep + 1)];
    const stored = loadTemplates();
    const listed = source !== "builtin" && hasTemplate(stored, name);
    const cfg = source === "builtin" ? BUILTIN_TEMPLATES.find((t) => t.name === name)?.config : stored[name];
    // `listed`, not `cfg`: a stored entry that holds a falsy value is still the person's, and a pick of it says why it will not open.
    if (cfg || listed) openTemplate(cfg as ChartConfig);
    // A browser fires no `change` for the entry that is already selected, so a starter that stays
    // showing could never be applied twice (after changing the chart, to get it back). A starter
    // has nothing else to select it for. A saved template stays selected: Delete acts on the
    // selection, and picking one and deleting it is the way that works today.
    // applyConfig cleared the picker, as it does for every replacement; the saved template is the one pick that is
    // still named by the chart it just opened.
    picker.value = source === "builtin" || !(cfg || listed) ? "" : value;
  });

  // Picking a chart type elsewhere leaves a saved template's name showing over a chart that is no
  // longer it. The gallery is rebuilt on every pick, so the listener sits on its container.
  $("gallery").addEventListener("click", (e) => {
    if ((e.target as HTMLElement).closest(".thumb")) ($("template-list") as HTMLSelectElement).value = "";
  });

  $("template-delete").addEventListener("click", () => {
    const value = ($("template-list") as HTMLSelectElement).value;
    if (!value.startsWith("user:")) {
      // Starters (and the placeholder) can't be deleted. Said, because a press that does nothing reads as a broken button.
      if (value.startsWith("builtin:"))
        note("“{name}” is a starter and can't be deleted — only templates you saved yourself can.", "err", {
          name: value.slice("builtin:".length),
        });
      else if (Object.keys(loadTemplates()).length)
        note("Pick one of your saved templates first, then press Delete.", "err");
      else note("You have not saved any templates, so there is nothing to delete.", "err");
      return;
    }
    const name = value.slice("user:".length);
    const all = loadTemplates();
    const gone = all[name];
    if (!hasTemplate(all, name)) {
      // Another pane removed it since the list was drawn: nothing to delete, and nothing to offer back (an Undo would say "Restored"
      // and store nothing).
      renderTemplateList();
      note("“{name}” was already deleted, so there is nothing to delete.", "none", { name });
      return;
    }
    delete all[name];
    if (
      !storeTemplates(all, "Couldn't delete that template — this browser is not letting the pane store data ({error}).")
    )
      return;
    renderTemplateList();
    note("Deleted template “{name}”. Undo delete brings it back until your next action.", "none", { name });
    offerUndo(name, gone);
  });

  wireUndoOffer();
  renderTemplateList();
}
