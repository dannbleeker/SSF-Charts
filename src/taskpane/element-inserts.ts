import { AGENDA_MAX_CHAPTERS } from "../core/agenda";
import { buildTableScene, parseCell, PROCESS_FLOW_MAX_STEPS } from "../core/elements";
import type { Scene } from "../core/scene";
import {
  insertAgendaSlides,
  insertSceneIntoSlide,
  slideSize,
  takePictureRefused,
  takeUnnamedInsertLeft,
} from "../render/powerpoint";
import { phaseNote, type Guard } from "./action-guard";
import { agendaChapters, agendaDroppedCount, agendaSlide } from "./agenda-ui";
import { pictureForUndrawableMarks } from "./chart-picture";
import { $ } from "./dom";
import { insertLeftSentences, looseSaid } from "./failed-draw";
import { pluralKey, t, tn } from "./i18n";
import { checkScene, flowNamesCut, flowScene, flowStepsLeftOut, harveyScene, kpiScene } from "./elements-ui";
import { tableCells } from "./pane-state";
import { maxOf } from "../core/agg";
import { MAX_PART_IDS } from "../render/chart-tags";
import { placeOnCurrentSlide } from "./slide-placement";
import { appendToNote, note } from "./status";

/**
 * The Elements tab's insert buttons (Harvey ball, checkbox, process flow, KPI,
 * table) and the Agenda tab's. Each goes through `guard`, so it gets the busy
 * note, the Stop button and a verdict like every other host action.
 */

/** Where an element starts on a slide before anything on it moves it (they're compact shapes). */
const ELEMENT_ORIGIN = { left: 120, top: 160 };

/** What a table or a process flow keeps clear of the slide's edges where it can. */
const SLIDE_MARGIN = 18;

/**
 * Whether an element's scene would draw an empty frame: no nodes at all, or text nodes that are all
 * empty (whitespace counts as empty) and nothing else that carries meaning. A symbol or an
 * arrowhead is content in itself (a table cell that is only `[up]`), and a scene with no text node
 * at all (a Harvey ball, a checkbox) is a picture, not an empty box of words.
 */
function drawsNothingToRead(scene: Scene): boolean {
  if (!scene.nodes.length) return true;
  const texts = scene.nodes.filter((n) => n.kind === "text");
  if (!texts.length) return false;
  if (scene.nodes.some((n) => n.kind === "symbol" || n.kind === "arrowhead")) return false;
  return texts.every((n) => !n.text.trim());
}

/** The table's cells whose words are not printed whole: a column too narrow for its text cuts it, down to nothing. */
function tableCellsCut(scene: Scene): number {
  const printed = new Map(scene.nodes.flatMap((n) => (n.kind === "text" ? [[n.name, n.text] as const] : [])));
  let cut = 0;
  tableCells().forEach((row, r) =>
    row.forEach((raw, c) => {
      if (printed.get(`cell-text-${r}-${c}`)?.trim() !== parseCell(raw).text.trim()) cut++;
    }),
  );
  return cut;
}

/** What an element's note says when it had to be placed over what the slide already holds: no free spot of its size anywhere on it. */
const noRoomSentence = (what: string) =>
  t("No free room on the slide, so the {what} was placed over what is there. Drag it where you want it.", { what });

/** What of the typed element is not on the slide, or not whole: a green "Done." over it would hide that. */
function shortSentences(short: {
  flowLeftOut: number;
  namesCut: number;
  cellsCut: number;
  tooTall: boolean;
}): string[] {
  const { flowLeftOut, namesCut, cellsCut } = short;
  return [
    flowLeftOut &&
      tn(
        flowLeftOut,
        "Inserted the first {max} steps — 1 more was left out, as a process flow holds at most {max}.",
        "Inserted the first {max} steps — {n} more were left out, as a process flow holds at most {max}.",
        { max: PROCESS_FLOW_MAX_STEPS, n: flowLeftOut },
      ),
    namesCut &&
      tn(
        namesCut,
        "1 step's name is cut short. Shorten it, or use fewer steps.",
        "{n} steps' names are cut short. Shorten them, or use fewer steps.",
        { n: namesCut },
      ),
    cellsCut &&
      tn(
        cellsCut,
        "1 cell of the table is cut short or blank: its column is too narrow. Shorten the text, remove columns, or transpose the sheet.",
        "{n} cells of the table are cut short or blank: their columns are too narrow. Shorten the text, remove columns, or transpose the sheet.",
        { n: cellsCut },
      ),
    short.tooTall &&
      t(
        "The table is taller than the slide, so its last rows are off it. Remove rows, or split the table over two slides.",
      ),
  ].filter((said) => typeof said === "string");
}

/** The empty-box sentence names the steps box; the placement note names what was placed, the process flow. */
const FLOW_BOX = "process flow steps box";

/** The Elements tab's insert buttons, each placed like a chart. */
export function wireElementInserts(guard: Guard): void {
  for (const [id, scene, what] of [
    ["harvey-insert", harveyScene, "Harvey ball"],
    ["check-insert", checkScene, "checkbox"],
    ["flow-insert", flowScene, FLOW_BOX],
    ["kpi-insert", kpiScene, "KPI tile"],
    [
      "table-insert",
      (room: { width: number; height: number }) =>
        buildTableScene(tableCells(), Math.min(480, room.width), {
          totalRow: ($("table-total") as HTMLInputElement).checked,
          maxHeight: room.height,
        }),
      "table",
    ],
  ] as const) {
    const btn = $(id) as HTMLButtonElement;
    btn.disabled = false;
    btn.addEventListener(
      "click",
      guard(async () => {
        const table = id === "table-insert";
        // Every cell is a shape: refused before the build, which takes up to half a minute. The grid mounts a window of
        // 20,000 cells, but the sheet behind it holds up to 256 series of 4096 categories (`MAX_SHEET_CELLS`).
        if (table && tableCells().length * maxOf(tableCells().map((r) => r.length)) > MAX_PART_IDS) {
          note("Nothing inserted — the table has more cells than a slide can hold. Use fewer rows or columns.", "err");
          return;
        }
        // The two that can be larger than a slide are built to it: a portrait slide is narrower than their 480 points.
        const slide = table || id === "flow-insert" ? await slideSize() : { width: Infinity, height: Infinity };
        const built = scene({ width: slide.width - 2 * SLIDE_MARGIN, height: slide.height - 2 * SLIDE_MARGIN });
        // Counted before the insert: the box can be edited while it runs.
        const flowLeftOut = id === "flow-insert" ? flowStepsLeftOut() : 0;
        const namesCut = id === "flow-insert" ? flowNamesCut(built) : 0;
        const cellsCut = table ? tableCellsCut(built) : 0;
        /**
         * A SCENE WITH NO NODES DRAWS NOTHING, and so does one whose every text is blank: a KPI
         * tile with no label, value or delta is an empty frame. `guard` would close either press
         * with "Done." in green (see `wireAgendaInsert`, which refuses the same shape of press).
         * Every element goes through the same check so the next one cannot be forgotten.
         */
        if (drawsNothingToRead(built)) {
          if (cellsCut) {
            note(
              "Nothing inserted — the table has too many columns to read side by side. Remove some, or transpose the sheet.",
              "err",
            );
            return;
          }
          note("Nothing inserted — the {what} is empty, so there is nothing to draw.", "err", { what });
          return;
        }
        /**
         * ELEMENTS GET THE SAME TREATMENT AS CHARTS, and they are where it
         * matters most: a Harvey ball is a WEDGE at every fraction between 1%
         * and 99% — 0% and 100% are ellipses and survive, so a host without
         * rotation loses exactly the informative range and draws an empty
         * ring — and a table `[up]`/`[down]` cell is an arrowhead that
         * vanishes while its text stays.
         *
         * This path calls `insertSceneIntoSlide` directly and never went near
         * `chartPicture`, so shipping the guard on the chart path alone left
         * the two element kinds that need it most dropping their glyphs in
         * silence.
         */
        const undrawable = await pictureForUndrawableMarks(built);
        /**
         * THROUGH THE SAME PLACEMENT AS A CHART — beside, below, or the cascade — and not a fixed
         * point. Two inserts at one fixed point landed exactly on each other. Only the POSITION is
         * taken: an element cannot be rescaled after it is built, so a place that fits only scaled
         * down is not offered (`fullSize`: any free spot of its own size is looked for before the
         * cascade), and it is never poured into an empty body placeholder (a Harvey ball is not a chart).
         */
        const { at, occupied } = await placeOnCurrentSlide(built, {
          origin: ELEMENT_ORIGIN,
          fill: false,
          fullSize: true,
        });
        // One that would hang off the slide goes up or left: to the margin, or past it where only that keeps it on the slide.
        const onSlide = (start: number, size: number, slideSide: number) =>
          Math.min(start, Math.max(0, Math.min(SLIDE_MARGIN, slideSide - size), slideSide - SLIDE_MARGIN - size));
        const top = onSlide(at.top, built.height, slide.height);
        const left = onSlide(at.left, built.width, slide.width);
        const inserted = await insertSceneIntoSlide(
          built,
          { left, top, ...(undrawable?.png ? { pictureBase64: undrawable.png } : {}) },
          phaseNote,
        );
        // AFTER the insert, like every other warning here: the insert's first
        // act is `onPhase("context")`, which overwrites a note posted before
        // it. See `chartPicture`'s own comment.
        // A picture is a SUCCESS — the element went in complete — so it settles as
        // "ok"; only the shapes-with-marks-missing case is an error.
        // ON TOP OF WHAT IS THERE is said, because "Done." over an element that landed on a chart reads as a placement that worked.
        // Only when the slide was read: a host that would not describe it gets the cascade for want of anything better, and "no free
        // room" would be a claim about a slide nobody saw.
        const over =
          occupied?.length && at.moved === "cascade"
            ? noRoomSentence(what === FLOW_BOX ? "process flow" : what)
            : undefined;
        // What the draw left, in the words every flow uses; an element has no settings, so none of those are said of it.
        const pictureRefused = takePictureRefused();
        const leftOver = inserted ?? takeUnnamedInsertLeft();
        const leftSaid = [...insertLeftSentences(leftOver, pictureRefused), ...looseSaid(leftOver)];
        // The rescue's warning says a picture went in: only when one did.
        const shortSaid = shortSentences({ flowLeftOut, namesCut, cellsCut, tooTall: built.height > slide.height });
        const warn = undrawable && !pictureRefused ? undrawable.warn : "";
        const said = [warn, ...leftSaid, ...shortSaid].filter(Boolean);
        const status = leftSaid.length || shortSaid.length || (undrawable && !undrawable.png) ? "err" : "ok";
        if (said.length) note(said.join(" "), status);
        if (over) {
          if (said.length) appendToNote(over, status);
          else note(over, "ok");
        }
      }),
    );
  }
}

/** Agenda: one slide per chapter, each highlighting its own. */
export function wireAgendaInsert(guard: Guard): void {
  const agendaBtn = $("agenda-insert") as HTMLButtonElement;
  agendaBtn.disabled = false;
  agendaBtn.addEventListener(
    "click",
    guard(async () => {
      const chapters = agendaChapters();
      /**
       * A SILENT RETURN IS "Done." IN GREEN OVER AN INSERT THAT NEVER HAPPENED.
       *
       * `guard` closes out an action that posted no end state of its own by
       * printing "Done." in green — it asks `noteIsBusy` whether the run was
       * closed out, so that fallback is reliable. That makes a bare
       * `return` here the one thing this pane must not do: press Insert with
       * the chapters box empty — or holding nothing but blank lines, which
       * `agendaChapters` filters away — and the pane reported success for zero
       * slides. A verdict that cannot tell "did the thing" from "did nothing"
       * is the defect class this file has spent the most effort on.
       *
       * An "err" note rather than a disabled button, and that is a choice: the
       * pane's other two refusals — "No steps to copy yet." and "No run to
       * save yet…" — let the press land and then say why nothing came of it. A
       * button that greys itself out says only that it is unavailable, never
       * which of the pane's boxes is the empty one.
       */
      if (!chapters.length) {
        note("Nothing inserted — the agenda chapters box is empty. Put one chapter per line.", "err");
        return;
      }
      const dropped = agendaDroppedCount();
      const { width, height } = await slideSize();
      const incomplete = await insertAgendaSlides(chapters.map((_, i) => agendaSlide(chapters, i, { width, height })));
      // AFTER the insert, so its own phase notes do not overwrite it. Lines past the cap are not
      // inserted, and a green "Done." over a shorter agenda than was typed would hide that.
      if (dropped) {
        note(
          pluralKey(
            dropped,
            "Inserted the first {max} chapters — 1 more line was left out, as an agenda holds at most {max}.",
            "Inserted the first {max} chapters — {n} more lines were left out, as an agenda holds at most {max}.",
          ),
          "err",
          { max: AGENDA_MAX_CHAPTERS, n: dropped },
        );
      }
      // Slides the host kept only part of: ungrouped, nothing else would say so.
      if (incomplete.length) {
        const said = tn(
          incomplete.length,
          "The agenda slide for chapter {list} is missing some of its shapes, because PowerPoint did not keep everything it was sent. Delete the agenda slides and insert the agenda again.",
          "The agenda slides for chapters {list} are missing some of their shapes, because PowerPoint did not keep everything it was sent. Delete the agenda slides and insert the agenda again.",
          { list: incomplete.map((i) => i + 1).join(", ") },
        );
        if (dropped) appendToNote(said, "err");
        else note(said, "err");
      }
    }),
  );
}
