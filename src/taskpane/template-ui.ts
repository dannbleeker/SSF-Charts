import { capText, oneLine } from "../core/authored-text";
import { isRecord } from "../core/config-parts";
import { isImeKey } from "./ime-key";
import { DEFAULT_SIZE } from "../core/chart";
import type { ChartConfig } from "../core/types";
import { applyConfig, kindLabel } from "./apply-config";
import { $ } from "./dom";
import { keepFocusWhile } from "./focus";
import { currentConfig, state } from "./pane-state";
import { refusedShape } from "./export-io";
import { dropNote, note, noteUntilEdit } from "./status";
import { BUILTIN_TEMPLATES } from "./templates";

/** The template picker: starters shipped with the pane and the user's own saved templates, kept in browser storage under a typed name. */

const TEMPLATES_KEY = "ssf-charts-templates";

/**
 * The previous storage key, read when the new one is empty. Read-through rather than a migration write: nothing is deleted, so a
 * downgrade still finds its templates.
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

/** Whether the table holds an entry under `name`, whatever it holds (null, 0, "" and false are stored templates too). The build has no `Object.hasOwn`. */
const hasTemplate = (all: Record<string, ChartConfig>, name: string): boolean =>
  Object.prototype.hasOwnProperty.call(all, name);

/**
 * The saved templates, on an object with NO prototype. The table is keyed by whatever the user typed, so `__proto__` must store and read
 * back as an ordinary entry, and `constructor` or `toString` must not find an inherited function.
 */
function loadTemplates(): Record<string, ChartConfig> {
  const empty = () => Object.create(null) as Record<string, ChartConfig>;
  try {
    // `JSON.parse` creates `__proto__` as an OWN property, so it survives the round trip once the target cannot be re-parented.
    const stored: unknown = JSON.parse(readStored(TEMPLATES_KEY, LEGACY_TEMPLATES_KEY) ?? "{}");
    // Only a table of templates is one (stored text would give a phantom template per character). A single entry is judged when
    // it is chosen: see `openTemplate`.
    return isRecord(stored) ? Object.assign(empty(), stored) : empty();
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
 * Ask for a template name, inline (the pane must not call `prompt()`: a native modal blocks the host too).
 * Resolves to a trimmed name, or null when the user backs out. Every handler comes off on the way out.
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
  // `maxlength` holds what is typed, not what is written into the box.
  input.value = capText(suggested, input.maxLength);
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
    // Enter and Escape both answer. The key is used up here: answering moves focus to "Save as template" while the key is still
    // going down, and the browser would give that same Enter to the button, which opened the row again.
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
 * Write the template table back, and SAY SO when the browser refuses: `setItem` throws in an iframe with site data blocked or a
 * full quota, and a save that silently did not happen is found only the next time the pane opens.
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
 * Open a stored template as the pane's chart, or REFUSE it and leave the pane as it was. A stored entry is as foreign as pasted JSON,
 * so it gets the JSON box's two refusals: the shape check, then whatever `applyConfig` throws.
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
 * The deleted template, held until the next action so a button next to the picker can put it back (a confirmation would be a native
 * modal, which the pane must not call). Any other click, edit or pick in the pane ends the offer; focus goes back to the picker.
 */
let offered: { name: string; cfg: ChartConfig } | null = null;

const UNDO_OFFER = "Deleted template “{name}”. Undo delete brings it back until your next action.";

function endUndoOffer(): void {
  if (!offered) return;
  offered = null;
  // The note names a button that goes with the offer.
  dropNote(UNDO_OFFER);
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
  // (Tab to the button is how a keyboard user reaches it), but the click, edit, pick or paste it leads to does.
  for (const type of ["click", "input", "change", "paste"])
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
  // The pane's undo and redo by keyboard are edits too, and fire none of the three.
  document.addEventListener(
    "keydown",
    (e) => {
      if (offered && (e.ctrlKey || e.metaKey) && /^[zy]$/i.test(e.key)) endUndoOffer();
    },
    true,
  );
}

/** Wire the save / pick / delete buttons and fill the picker. Called once, at boot. */
export function wireTemplates(): void {
  $("template-save").addEventListener("click", async () => {
    const name = await askTemplateName(oneLine(state.title) || kindLabel(state.kind));
    if (!name) return;
    const all = loadTemplates();
    // A name already in use is REPLACED; the earlier template is gone for good, so the pane says it happened.
    const replaced = name in all;
    all[name] = currentConfig();
    if (
      !storeTemplates(all, "Couldn't save that template — this browser is not letting the pane store data ({error}).")
    )
      return;
    renderTemplateList();
    note(replaced ? "Replaced template “{name}”." : "Saved template “{name}”.", "none", { name });
  });

  const picker = $("template-list") as HTMLSelectElement;
  // On Windows an arrow key on the closed box picks the next entry. A starter then keeps its place until the box is left: cleared at
  // once, every press began at the first one again.
  let byKey = false;
  picker.addEventListener("keydown", () => (byKey = true));
  picker.addEventListener("pointerdown", () => (byKey = false));
  picker.addEventListener("blur", () => {
    if (picker.value.startsWith("builtin:")) picker.value = "";
  });
  picker.addEventListener("change", () => {
    const value = picker.value;
    if (!value) return;
    const sep = value.indexOf(":");
    const [source, name] = [value.slice(0, sep), value.slice(sep + 1)];
    const stored = loadTemplates();
    const listed = source !== "builtin" && hasTemplate(stored, name);
    // Removed by another pane since the list was filled: a pick that did nothing would read as a broken list.
    if (source !== "builtin" && !listed) {
      renderTemplateList();
      note("“{name}” was already deleted.", "none", { name });
      return;
    }
    const cfg = source === "builtin" ? BUILTIN_TEMPLATES.find((t) => t.name === name)?.config : stored[name];
    // `listed`, not `cfg`: a stored entry that holds a falsy value is still the person's, and a pick of it says why it will not open.
    if (cfg || listed) openTemplate(cfg as ChartConfig);
    // applyConfig cleared the picker. A starter picked with the mouse stays cleared (a browser fires no `change` for the entry already selected, so it
    // could not be applied twice); a saved template is re-selected, because Delete acts on the selection.
    picker.value = (source === "builtin" && !byKey) || !(cfg || listed) ? "" : value;
  });

  // Picking a chart type elsewhere leaves a saved template's name showing over a different chart. The gallery is rebuilt on every
  // pick, so the listener sits on its container.
  $("gallery").addEventListener("click", (e) => {
    if ((e.target as HTMLElement).closest(".thumb")) ($("template-list") as HTMLSelectElement).value = "";
  });

  $("template-delete").addEventListener("click", () => {
    const value = ($("template-list") as HTMLSelectElement).value;
    // A second press, as of a double click: the template it was for is gone, and the note says how to get it back.
    if (offered && !value) return;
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
      // Another pane removed it since the list was drawn: nothing to offer back (an Undo would say "Restored" and store nothing).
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
    note(UNDO_OFFER, "none", { name });
    offerUndo(name, gone);
  });

  wireUndoOffer();
  renderTemplateList();
}
