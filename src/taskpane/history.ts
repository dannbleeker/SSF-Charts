import type { EditTarget } from "../render/powerpoint";
import type { ChartConfig } from "../core/types";
import type { StoredScale } from "./same-scale";
import { forgetParkedNudges, indexFieldsOf, type IndexFields, type StructureChange } from "./index-shift";
import { state } from "./pane-state";

/**
 * The datasheet's undo timeline: a stack of serialised snapshots of everything an edit changes. Pure state; the DOM
 * side is `sheet-history.ts`. Single instance: the stacks below are the pane's one history.
 */

/**
 * What a row or column edit did to the index fields (`index-shift.ts`): the changes the grid reported, and the fields
 * before the first and after the last. Undo applies the inverse of the changes to the fields as they are then.
 */
export interface StructureStep {
  changes: StructureChange[];
  pre: IndexFields;
  post: IndexFields;
}

/**
 * A whole chart as the pane held it: its config as JSON (a copy) and the slide chart it was editing, if any. `cells`
 * is the grid exactly as typed: the config holds the evaluated data, so formulas travel here.
 */
export interface HeldChart {
  json: string;
  target: EditTarget | null;
  cells?: string;
  /** The nudges of scatter points whose X or Y was blank (`heldNudges`): the config no longer has them. */
  nudges?: [number, unknown][];
  /** `state.seriesMeta` as JSON: the config does not hold what a Transpose parks there (`carry`, `opening`). */
  meta?: string;
  /** `state.axisUnderDatamarks`: the plain value axis a Datamark tick replaced, which the untick gives back. */
  underDatamarks?: boolean;
  /** `state.tablePin`: the Same scale pin a table of sparklines set aside, which its last row alone gets back. */
  tablePin?: typeof state.tablePin;
  /**
   * `state.style` and `state.paletteName` as JSON: the config's `style` is what the chart is DRAWN with, the deck's or the imported style
   * included, and read back it would pass for the chart's own.
   */
  look?: string;
}

/**
 * One undo step: the serialised state, and the structure edit that produced it (if any). `whole` marks a step that
 * replaced the chart (a type pick, a template, Edit selected chart, a loaded JSON) and holds the chart on both sides.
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

/** How many steps Ctrl+Z goes back. The stack holds one entry more: the state before the oldest step. */
const MAX_STEPS = 100;
const undoStack: Entry[] = [];
const redoStack: Entry[] = [];

/**
 * How much the two stacks may hold, in characters of snapshot text (about a byte each). A snapshot is the whole
 * sheet, so the step cap alone would let a large chart hold far too much; past this budget the oldest steps go first.
 * The newest step and its baseline always stay, so one Ctrl+Z works however large the chart is.
 */
export const HISTORY_BYTE_BUDGET = 64 * 1024 * 1024;
let byteBudget = HISTORY_BYTE_BUDGET;

/** TEST ONLY: lower (or, with no argument, restore) the byte budget. */
export function setHistoryByteBudgetForTest(bytes: number = HISTORY_BYTE_BUDGET): void {
  byteBudget = bytes;
}

/** What a held chart weighs: its config text and, for a chart on a slide, the cells it was read from. */
const heldBytes = (h: HeldChart) =>
  h.json.length + (h.cells?.length ?? 0) + (h.meta?.length ?? 0) + (h.look?.length ?? 0);

/** What one step holds: a chart swap carries the chart on both sides (`whole`) on top of the snapshot, and all of it counts. */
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

/** The grid has reported a row or column edit. Called before the index fields are shifted, so the fields as they stood are kept; the next `snapshot` takes the step. */
export function noteStructure(change: StructureChange): void {
  if (!pending) pending = { changes: [], pre: indexFieldsOf(state) };
  pending.changes.push(change);
}

/**
 * What an undo step has to restore: the grid and the two arrays that hang off it by position. `seriesColors` and
 * `seriesMeta` are kept in step only by the `onStructure` handler, which fires on the edit and has no inverse, so
 * undo must restore them with the cells (a deleted middle row would come back wearing the next series' colour). Also
 * covers Transpose, whose `reset` empties both arrays. Serialising is the deep copy needed: `seriesMeta[i].colors`
 * is spliced in place.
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

/** The swatch whose pick is the history's newest step while a drag of its picker may still be extending it; -1 when none is open. */
let colourStep = -1;

/** The cell whose typing the newest undo step is, while the person is still in it. Typing is one step per cell, or about a hundred keystrokes would push the structure edits out of the step cap. */
let typingIn: string | undefined;

/** The run of typing ends: the next keystroke, even in the same cell, is a step of its own. */
export function endTyping() {
  typingIn = undefined;
}

/**
 * Take an undo step. `typedIn` names the cell a keystroke landed in: consecutive keystrokes in the same cell extend
 * one step. Anything else ends the run (a structure change, a paste, a colour pick, a chart swap, undo or redo, or
 * `endTyping` when the cell is left).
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
  if (undoStack.length > MAX_STEPS + 1) undoStack.shift();
  redoStack.length = 0;
  trimHistory();
  return true;
}

/**
 * A colour pick is an undo step of its own: otherwise it would be only cargo on the datasheet's steps and Ctrl+Z
 * would take the colour back with the cell edit. A native picker fires `input` continuously while dragged, so the
 * events of one drag extend one step; the picker's `change` closes it.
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

/** Start a fresh undo timeline at the current sheet, for each newly loaded chart, so Ctrl+Z does not replay the previous chart's cells. */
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
 * The pane has swapped its chart for another and the swap is one undo step: Ctrl+Z puts `from` back (kind, data and
 * options, not the grid alone) and Ctrl+Y the new one. Call it after the new chart is in `state`.
 */
export function recordChartSwap(from: HeldChart, to: HeldChart) {
  // The same chart again (its tile, the same JSON): no step that undoes nothing, and what was undone can still be redone.
  if (JSON.stringify(from) === JSON.stringify(to)) return;
  typingIn = undefined;
  colourStep = -1;
  pending = undefined;
  redoStack.length = 0;
  undoStack.push({ text: snapshotText(), whole: { from, to } });
  if (undoStack.length > MAX_STEPS + 1) undoStack.shift();
  trimHistory();
}

/**
 * A write replaced the slide chart `from` with `to` (a redraw gives it a new shape id), or took it away (`to` null):
 * every held chart that points at it follows. Targets are compared by slide and shape, as `sameChart` does (not
 * imported: edit-target.ts imports this file).
 */
export function retargetHeld(from: EditTarget, to: EditTarget | null): void {
  for (const held of heldCopiesOf(from)) held.target = to;
}

/** A chart's width and height, in points. */
export interface ChartSize {
  width: number;
  height: number;
}

/** Every chart the undo and redo steps hold that stands on the slide as `at`. */
function heldCopiesOf(at: EditTarget): HeldChart[] {
  return [...undoStack, ...redoStack]
    .flatMap((e) => (e.whole ? [e.whole.from, e.whole.to] : []))
    .filter((held) => held.target?.slideId === at.slideId && held.target.shapeId === at.shapeId);
}

/** What a write itself may change of a chart, beside what it was asked to draw: the size it kept, shapes for a picture, a shared axis. */
export type WrittenFields = ChartSize & Pick<ChartConfig, "render" | "scale">;

/**
 * A copy of a chart from before a write, brought up to what the write made of it: each of the fields the write knew (`was`) that
 * the copy still has as it was becomes what it is now. One that the copy has otherwise was set by the person, and is theirs.
 */
export function afterWrite(cfg: ChartConfig, was: WrittenFields, now: WrittenFields): ChartConfig {
  const next = { ...cfg };
  if (cfg.width === was.width) next.width = now.width;
  if (cfg.height === was.height) next.height = now.height;
  if (was.render !== now.render && cfg.render === was.render) next.render = now.render;
  if (was.scale !== now.scale) {
    const { min, autoMin, max, autoMax }: StoredScale = now.scale ?? {};
    const low = (cfg.scale?.min ?? null) === (was.scale?.min ?? null) ? { min, autoMin } : {};
    const high = (cfg.scale?.max ?? null) === (was.scale?.max ?? null) ? { max, autoMax } : {};
    next.scale = { ...cfg.scale, ...low, ...high };
  }
  return next;
}

/** A write changed the slide chart `at`: the copies the undo and redo steps hold of it learn what it changed. */
export function teachHeld(at: EditTarget, was: WrittenFields, now: WrittenFields): void {
  for (const held of heldCopiesOf(at))
    held.json = JSON.stringify(afterWrite(JSON.parse(held.json) as ChartConfig, was, now));
}

/** The chart held now, keeping the target it was recorded with when the pane has let go of that one (Insert as new); one gone from the slide has no target (`retargetHeld` cleared it). */
const keepTarget = (now: HeldChart, was: HeldChart): HeldChart => ({ ...now, target: now.target ?? was.target });

/** Step back: the snapshot to restore, or undefined when there is nothing earlier than the baseline. The step undone moves to the redo stack. */
export function undoStep(hold?: () => HeldChart | null): HistoryMove | undefined {
  typingIn = undefined;
  // A picker still open goes on firing: its next event is a step of its own.
  colourStep = -1;
  if (undoStack.length <= 1) return undefined;
  const undone = undoStack.pop()!;
  // Redo returns the chart as it stands now: what was set after the swap is no step of its own.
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
  // The same the other way, for the next Ctrl+Z.
  const now = entry.whole && hold?.();
  if (entry.whole && now) entry.whole.from = keepTarget(now, entry.whole.from);
  undoStack.push(entry);
  trimHistory();
  return { snap: entry.text, step: entry.step, chart: entry.whole?.to };
}
