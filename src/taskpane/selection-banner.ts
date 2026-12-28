import { $, setLiveDisplay } from "./dom";
import { keepFocusWhile } from "./focus";
import { sameChart, state } from "./pane-state";
import { dropShapeSelection, type EditTarget } from "../render/powerpoint";

/** The chart last seen selected on the slide. */
let selected: EditTarget | null = null;

export const selectedIs = (target: EditTarget): boolean => sameChart(selected, target);

export function selectionIs(target: EditTarget | null): void {
  selected = target;
  renderSelectionBanner();
}

/** Deselect the shapes on the slide before a draw: the pane made the move itself, so it knows without a read that no chart is selected. */
export async function deselectShapes(): Promise<void> {
  if (await dropShapeSelection()) selectionIs(null);
}

/** A write gave the chart `from` a new target. The pane's own follows next, and draws the banner. */
export function selectionFollows(from: EditTarget, to: EditTarget): void {
  if (selectedIs(from)) selected = to;
}

/**
 * Show or hide the banner that offers to load the selected chart: shown unless that chart IS the one the pane holds. Called when
 * either changes. Written only when it changes: the banner is a live region, and an identical re-write may be announced again.
 *
 * Its button, "Edit it", is the control a keyboard user has just pressed when the banner goes (loading the chart
 * hides it), and a browser drops focus to the page when the element holding it disappears. Focus goes to the chart
 * title, the first thing to edit in the chart that was just loaded, else to the Insert button.
 */
export function renderSelectionBanner(): void {
  const banner = $("selection-banner");
  const display = selected && !sameChart(selected, state.editTarget) ? "" : ("none" as const);
  if (banner.style.display === display) return;
  keepFocusWhile(banner, () => {
    setLiveDisplay(banner, display);
  }, [
    document.getElementById("chart-title"),
    document.getElementById("insert"),
    document.getElementById("more-actions"),
  ]);
}
