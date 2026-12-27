import type { EditTarget } from "../render/powerpoint";
import type { ChartConfig } from "../core/types";
import { forgetParkedNudges, indexFieldsOf, type IndexFields, type StructureChange } from "./index-shift";
import { state } from "./pane-state";

/**
 * The datasheet's undo timeline: a stack of serialised snapshots of everything an
 * edit changes. Pure state — the DOM side (restoring a snapshot, the Ctrl+Z
 * listener) is `sheet-history.ts`. Single instance: the stacks below ARE the
 * pane's one history.
 *
 * Ctrl+Z / Ctrl+Y act on it while the pane has focus — except inside a text box
 * other than the grid, which keeps its own (see `ownsTextUndo`).
 */

/**
 * What a row or column edit did to the index fields (`index-shift.ts`): the
 * changes the grid reported, and the fields before the first and after the last.
 * Undo applies the INVERSE of the changes to the fields as they are then — a
 * snapshot of the fields from before the step knows nothing the panel did since.
 */
export interface StructureStep {
  changes: StructureChange[];
  pre: IndexFields;
  post: IndexFields;
}

/**
 * A whole chart as the pane held it: its config as JSON (a copy, so nothing the pane does next
 * reaches it) and the slide chart it was editing, if it was editing one.
 *
 * `cells` is the grid exactly as typed (JSON). The config holds the EVALUATED data, so a formula cell
 * came back as its number; the formulas, and anything else only the grid keeps, travel here.
 */
export interface HeldChart {
  json: string;
  target: EditTarget | null;
  cells?: string;
  /** The nudges of scatter points whose X or Y was blank (`heldNudges`): the config no longer has them. */
  nudges?: [number, unknown][];
  /**
   * `state.seriesMeta` as JSON. The config does not hold what a Transpose parks there (`carry`, `opening`), so a restore from the
   * config alone lost the series colours the next Transpose gives back.
   */
  meta?: string;
  /** `state.axisUnderDatamarks`: the plain value axis a Datamark tick replaced, which the untick gives back. */
  underDatamarks?: boolean;
  /** `state.tablePin`: the Same scale pin a table of sparklines set aside, which its last row alone gets back. */
  tablePin?: typeof state.tablePin;
}

/**
 * One undo step: the serialised state, and the structure edit that produced it (if it was one).
 * `whole` marks a step that REPLACED the chart — a type pick, a template, Edit selected chart, a
 * loaded JSON — and holds the chart on both sides of it, because the snapshot knows only the grid.
 */
interface Entry {
  text: string;
  step?: StructureStep;
  whole?: { from: HeldChart; to: HeldChart };
}

/**
 * What Ctrl+Z / Ctrl+Y hands the pane: the snapshot to put back, and the structure step it crosses.
 * `chart` is set when the step replaced the whole chart: the pane puts that chart back instead.
 */
export interface HistoryMove {
  snap: string;
  step?: StructureStep;
  chart?: HeldChart;
}

const undoStack: Entry[] = [];
const redoStack: Entry[] = [];

/**
 * How much the two stacks may hold, in characters of snapshot text (about a byte each: the text is JSON of
 * cells and numbers). A snapshot is the WHOLE sheet, so the 100-step cap alone let a 256 x 4096 chart hold
 * 100 x 8.5 MB; past this budget the OLDEST steps go first. The newest step and its baseline always stay, so
 * one Ctrl+Z works however large the chart is.
 */
export const HISTORY_BYTE_BUDGET = 64 * 1024 * 1024;
let byteBudget = HISTORY_BYTE_BUDGET;

/** TEST ONLY: lower (or, with no argument, restore) the byte budget. */
export function setHistoryByteBudgetForTest(bytes: number = HISTORY_BYTE_BUDGET): void {
  byteBudget = bytes;
}

/** What a held chart weighs: its config text and, for a chart on a slide, the cells it was read from. */
const heldBytes = (h: HeldChart) => h.json.length + (h.cells?.length ?? 0) + (h.meta?.length ?? 0);

/**
 * What one step holds. A chart swap carries the chart on BOTH sides of it (`whole`), each its config JSON and
 * its cells, on top of the snapshot, and counting only the snapshot let 100 swaps of a 256 x 4096 chart hold
 * 195 MB against the 64 MB budget.
 */
const entryBytes = (e: Entry) => e.text.length + (e.whole ? heldBytes(e.whole.from) + heldBytes(e.whole.to) : 0);

/** The characters the undo and redo stacks hold: snapshot text and the charts a swap keeps on either side. */
export function historyBytes(): number {
  return [...undoStack, ...redoStack].reduce((n, e) => n + entryBytes(e), 0);
}

/**
 * Drop the oldest steps until the stacks fit the byte budget: the undo stack first, keeping its baseline and
 * newest step, then the redo stack from its far end, keeping the step Ctrl+Y reaches first.
 */
function trimHistory(): void {
  let bytes = historyBytes();
  while (bytes > byteBudget && undoStack.length > 2) bytes -= entryBytes(undoStack.shift()!);
  while (bytes > byteBudget && redoStack.length > 1) bytes -= entryBytes(redoStack.shift()!);
}

/** Structure changes reported by the grid since the last snapshot: they belong to the next one. */
let pending: { changes: StructureChange[]; pre: IndexFields } | undefined;

/**
 * The grid has reported a row or column edit. Called BEFORE the index fields are
 * shifted, so the fields as they stood are kept; the next `snapshot` takes the step.
 */
export function noteStructure(change: StructureChange): void {
  if (!pending) pending = { changes: [], pre: indexFieldsOf(state) };
  pending.changes.push(change);
}

/**
 * What an undo step has to restore — the grid AND the two arrays that hang off
 * it by position.
 *
 * It used to be the cells alone, and `seriesColors`/`seriesMeta` are kept in
 * step only by the `onStructure` handler in `sheet-history.ts`, which fires on the EDIT and has
 * no inverse. So undo rewound the grid and left the side-channels spliced: take
 * a three-series combo, delete the middle row, press Ctrl+Z, and the row comes
 * back wearing the colour and the combo type of the series that followed it —
 * a chart that now says something different, from a keystroke whose entire
 * promise is that it changes nothing.
 *
 * Transpose was worse: its `reset` branch empties both arrays, and undo brought
 * the cells back to an empty palette with no way to recover but re-importing
 * the original JSON.
 *
 * The unit of undo is now the whole thing an edit changes. Serialising is also
 * the deep copy this needs — `seriesMeta[i].colors` is spliced in place.
 */
function snapshotText(): string {
  return JSON.stringify({
    cells: state.sheet.cells,
    seriesColors: state.seriesColors,
    seriesMeta: state.seriesMeta,
    // The index-valued config fields that follow a row or column edit (`index-shift.ts`).
    idx: indexFieldsOf(state),
  });
}

/**
 * The swatch whose pick is the history's NEWEST step, while a drag of its picker
 * may still be extending it; -1 when no pick is open.
 */
let colourStep = -1;

/**
 * The cell whose typing the NEWEST undo step is, while the person is still in it; undefined otherwise. Typing
 * is one step per cell: a step per keystroke meant Ctrl+Z took off one character of a label, and about a hundred
 * keystrokes pushed the structure edits out of the 100-step history.
 */
let typingIn: string | undefined;

/** The run of typing ends: the next keystroke, even in the same cell, is a step of its own. */
export function endTyping() {
  typingIn = undefined;
}

/**
 * Take an undo step. `typedIn` names the cell a keystroke landed in: consecutive keystrokes in the SAME cell extend
 * one step instead of adding one. Anything else ends the run (a structure change, a paste, a colour pick, a chart
 * swap, undo or redo, or `endTyping` when the cell is left).
 */
export function snapshot(typedIn?: string): boolean {
  colourStep = -1;
  const text = snapshotText();
  const taken = pending;
  pending = undefined;
  const top = undoStack[undoStack.length - 1];
  if (top?.text === text) return false;
  if (typedIn !== undefined && typedIn === typingIn && !taken && undoStack.length > 1 && !top.whole) {
    redoStack.length = 0;
    // Typed back to what it was before the run began: no step is left.
    if (undoStack[undoStack.length - 2].text === text) {
      undoStack.pop();
      typingIn = undefined;
    } else
      undoStack[undoStack.length - 1] = { ...top, text, step: top.step && { ...top.step, post: indexFieldsOf(state) } };
    return true;
  }
  typingIn = typedIn;
  undoStack.push({ text, step: taken && { changes: taken.changes, pre: taken.pre, post: indexFieldsOf(state) } });
  if (undoStack.length > 100) undoStack.shift();
  redoStack.length = 0;
  trimHistory();
  return true;
}

/**
 * A colour pick is an undo step.
 *
 * The snapshot holds `seriesColors`, so it WAS part of history — but only as
 * cargo on the datasheet's steps. A pick made after the last edit was not a step
 * of its own, and Ctrl+Z restored the colours of the snapshot before it: the cell
 * edit came back and the colour went with it, silently, and Ctrl+Y returned the
 * cell and not the colour because the redo entry predates the pick.
 *
 * A native picker fires `input` continuously while it is dragged, and a step per
 * event would push the datasheet's own history out of its 100 entries in one drag
 * — so the events of one drag extend ONE step. The picker's `change` closes it.
 */
export function recordColourPick(i: number) {
  typingIn = undefined;
  if (colourStep === i && undoStack.length > 1) undoStack[undoStack.length - 1] = { text: snapshotText() };
  else if (snapshot()) colourStep = i;
}

/** The picker is let go: the next pick on the same swatch is a step of its own. */
export function endColourPick() {
  colourStep = -1;
}

/**
 * Start a fresh undo timeline at the current sheet — the same baseline boot
 * establishes, re-established for each newly loaded chart. Without it Ctrl+Z
 * replayed the previous chart's cells into the new one.
 */
export function resetHistory() {
  typingIn = undefined;
  undoStack.length = 0;
  redoStack.length = 0;
  colourStep = -1;
  pending = undefined;
  forgetParkedNudges();
  undoStack.push({ text: snapshotText() });
}

/**
 * The pane has swapped its chart for another and the swap is ONE undo step: Ctrl+Z puts `from` back
 * (kind, data and options, not the grid alone) and Ctrl+Y the new one. The steps before it stay, so
 * the earlier chart's own edits are still undoable behind it. Call it AFTER the new chart is in `state`.
 */
export function recordChartSwap(from: HeldChart, to: HeldChart) {
  typingIn = undefined;
  colourStep = -1;
  pending = undefined;
  redoStack.length = 0;
  undoStack.push({ text: snapshotText(), whole: { from, to } });
  if (undoStack.length > 100) undoStack.shift();
  trimHistory();
}

/**
 * A write replaced the slide chart `from` with `to` (a redraw gives it a new shape id), or took it away (`to` null): every held
 * chart that points at it follows. Undo and redo put a held chart back with the target it was recorded with, and a stale one
 * said "That chart is no longer on the slide" over a chart that was there. Edit targets are compared by slide and shape, as
 * `sameChart` does (not imported: edit-target.ts imports this file).
 */
export function retargetHeld(from: EditTarget, to: EditTarget | null): void {
  for (const e of [...undoStack, ...redoStack]) {
    for (const held of e.whole ? [e.whole.from, e.whole.to] : []) {
      if (held.target && held.target.slideId === from.slideId && held.target.shapeId === from.shapeId) held.target = to;
    }
  }
}

/**
 * Same scale wrote a new axis to the slide chart `at`: a held copy of it that had the old axis gets the new one. Put back by Ctrl+Z
 * without it, the next Update took the shared scale off the slide again and said "Done.".
 */
export function rescaleHeld(at: EditTarget, was: ChartConfig["scale"], scale: ChartConfig["scale"]): void {
  const range = (s: ChartConfig["scale"]) => `${s?.min ?? ""}|${s?.max ?? ""}`;
  for (const e of [...undoStack, ...redoStack]) {
    for (const held of e.whole ? [e.whole.from, e.whole.to] : []) {
      if (held.target?.slideId !== at.slideId || held.target.shapeId !== at.shapeId) continue;
      const cfg = JSON.parse(held.json) as ChartConfig;
      if (range(cfg.scale) === range(was)) held.json = JSON.stringify({ ...cfg, scale });
    }
  }
}

/**
 * The chart held now, still pointing at the slide chart it was recorded with when the pane has let go of that one (Insert as new):
 * the chart is on its slide. One that is gone from the slide has no target left to keep (`retargetHeld` cleared it).
 */
const keepTarget = (now: HeldChart, was: HeldChart): HeldChart => ({ ...now, target: now.target ?? was.target });

/**
 * Step back: the snapshot to restore, or undefined when there is nothing earlier
 * than the baseline. The step just undone moves to the redo stack.
 */
export function undoStep(hold?: () => HeldChart | null): HistoryMove | undefined {
  typingIn = undefined;
  // A picker still open goes on firing: its next event is a step of its own, not an overwrite of the one restored here.
  colourStep = -1;
  if (undoStack.length <= 1) return undefined;
  const undone = undoStack.pop()!;
  // Redo returns the chart as it stands NOW: the title, options and boxes set after the swap are no steps of their own.
  const now = undone.whole && hold?.();
  if (undone.whole && now) undone.whole.to = keepTarget(now, undone.whole.to);
  redoStack.push(undone);
  trimHistory();
  return { snap: undoStack[undoStack.length - 1].text, step: undone.step, chart: undone.whole?.from };
}

/** Step forward: the snapshot to restore, or undefined when nothing was undone. */
export function redoStep(hold?: () => HeldChart | null): HistoryMove | undefined {
  typingIn = undefined;
  colourStep = -1;
  if (!redoStack.length) return undefined;
  const entry = redoStack.pop()!;
  // The same the other way: the next Ctrl+Z returns the earlier chart with what was changed on it since the undo.
  const now = entry.whole && hold?.();
  if (entry.whole && now) entry.whole.from = keepTarget(now, entry.whole.from);
  undoStack.push(entry);
  trimHistory();
  return { snap: entry.text, step: entry.step, chart: entry.whole?.to };
}
