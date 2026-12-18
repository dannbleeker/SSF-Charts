import { indexFieldsOf } from "./index-shift";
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

const undoStack: string[] = [];
const redoStack: string[] = [];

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

export function snapshot(): boolean {
  colourStep = -1;
  const snap = snapshotText();
  if (undoStack[undoStack.length - 1] === snap) return false;
  undoStack.push(snap);
  if (undoStack.length > 100) undoStack.shift();
  redoStack.length = 0;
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
  if (colourStep === i && undoStack.length > 1) undoStack[undoStack.length - 1] = snapshotText();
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
  undoStack.length = 0;
  redoStack.length = 0;
  colourStep = -1;
  undoStack.push(snapshotText());
}

/**
 * Step back: the snapshot to restore, or undefined when there is nothing earlier
 * than the baseline. The step just undone moves to the redo stack.
 */
export function undoStep(): string | undefined {
  if (undoStack.length <= 1) return undefined;
  redoStack.push(undoStack.pop()!);
  return undoStack[undoStack.length - 1];
}

/** Step forward: the snapshot to restore, or undefined when nothing was undone. */
export function redoStep(): string | undefined {
  if (!redoStack.length) return undefined;
  const snap = redoStack.pop()!;
  undoStack.push(snap);
  return snap;
}
