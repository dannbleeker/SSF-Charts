/**
 * The "Elements" panel: harvey balls, checkboxes, process flow, and KPI tiles.
 * A self-contained widget group — it reads its own controls and paints its own
 * SVG previews, with no tie to the chart-editing state (`state`, the datasheet,
 * insert bookkeeping). Split out of app.ts so the pane controller shrinks and
 * this corner is unit-testable on its own. The inserts, the table's too, are in
 * `element-inserts.ts`; the table is not here because it builds from the shared datasheet, unlike these four.
 */
import { labelText } from "../core/authored-text";
import { mergedStyle } from "./pane-state";
import {
  buildHarveyBall,
  buildCheckbox,
  buildProcessFlow,
  buildKpiTile,
  PROCESS_FLOW_MAX_STEPS,
  type CheckState,
} from "../core/elements";
import { sceneToSvg } from "../render/svg";
import type { Scene } from "../core/scene";

const $ = <T extends HTMLElement>(id: string) => document.getElementById(id) as T;

export function harveyScene(): Scene {
  return buildHarveyBall(Number(($("harvey-pct") as HTMLInputElement).value) / 100, 24, mergedStyle());
}

export function checkScene(): Scene {
  return buildCheckbox(($("check-state") as HTMLSelectElement).value as CheckState, 20);
}

/** The non-empty, trimmed steps typed in the process-flow box (the builder draws the first `PROCESS_FLOW_MAX_STEPS`). */
function flowSteps(): string[] {
  return ($("flow-steps") as HTMLInputElement).value
    .split(",")
    .map((s) => s.trim())
    .filter(Boolean);
}

/** What is typed for the process flow: the steps, and the highlight box as a whole number. */
export interface FlowTyped {
  steps: string[];
  highlight: number;
  background?: string;
}
export function flowTyped(): FlowTyped {
  const highlight = Math.trunc(Number(($("flow-highlight") as HTMLInputElement).value));
  return { steps: flowSteps(), highlight, background: mergedStyle()?.background };
}

export function flowScene(room = { width: 480 }, { steps, highlight: typed, background } = flowTyped()): Scene {
  // Past the last drawn step means the last one; 0, empty or text is none. The box keeps what was typed.
  const drawn = Math.min(steps.length, PROCESS_FLOW_MAX_STEPS);
  const hl = typed >= 1 ? Math.min(typed, drawn) - 1 : -1;
  return buildProcessFlow(steps, hl, Math.min(480, room.width), 40, background);
}

/**
 * The highlight box goes up to the number of steps drawn. What it holds is left alone: this runs on every key in the steps box, and
 * emptying that box to type it anew would lose the highlight for good.
 */
function boundFlowHighlight(): void {
  ($("flow-highlight") as HTMLInputElement).max = String(Math.min(flowSteps().length, PROCESS_FLOW_MAX_STEPS));
}

/** How many of the drawn steps have their name cut short: `scene` is the flow as built from `steps`. */
export function flowNamesCut(scene: Scene, steps: string[]): number {
  return scene.nodes.filter(
    (n) => n.kind === "text" && n.text !== labelText(steps[Number(n.name?.slice("step-label-".length))]),
  ).length;
}

/** How many of the steps are past the cap (they are left out of the drawing). */
export const flowStepsLeftOut = (steps: string[]): number => Math.max(0, steps.length - PROCESS_FLOW_MAX_STEPS);

export function kpiScene(): Scene {
  return buildKpiTile({
    label: ($("kpi-label") as HTMLInputElement).value,
    value: ($("kpi-value") as HTMLInputElement).value,
    delta: ($("kpi-delta") as HTMLInputElement).value || undefined,
    goodIsUp: !($("kpi-down-good") as HTMLInputElement).checked,
  });
}

/** Repaint all four element previews from the current control values. */
export function renderElementPreviews(): void {
  boundFlowHighlight();
  $("harvey-val").textContent = `${($("harvey-pct") as HTMLInputElement).value}%`;
  // On the background the scenes choose their greys for.
  const on = { background: mergedStyle()?.background ?? "#ffffff" };
  $("harvey-preview").innerHTML = sceneToSvg(harveyScene(), on);
  $("check-preview").innerHTML = sceneToSvg(checkScene(), on);
  $("flow-preview").innerHTML = sceneToSvg(flowScene(), on);
  $("kpi-preview").innerHTML = sceneToSvg(kpiScene(), on);
}

/** Wire live previews to the element controls and paint the initial state. */
export function wireElementPreviews(): void {
  for (const id of [
    "harvey-pct",
    "check-state",
    "flow-steps",
    "flow-highlight",
    "kpi-label",
    "kpi-value",
    "kpi-delta",
    "kpi-down-good",
  ]) {
    $(id).addEventListener("input", renderElementPreviews);
  }
  // A style is imported or loaded on other tabs (see `wireAgendaPreview`).
  document.querySelectorAll(".tabs .tab").forEach((tab) => {
    for (const event of ["click", "focus"]) tab.addEventListener(event, renderElementPreviews);
  });
  renderElementPreviews();
}
