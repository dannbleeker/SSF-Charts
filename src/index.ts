/**
 * SSF Charts library entry: the pure chart engine, consumable outside the
 * add-in (batch SVG rendering, .ppttc-style automation pipelines, tests).
 */
export { buildChart, valueExtent, DEFAULT_SIZE, carriedRowRoles } from "./core/chart";
export { finiteNumber } from "./core/authored-number";
export { isNoText } from "./core/authored-text";
export { tooDeep, tooLong, tooManyParts } from "./core/config-parts";
export { estimateNodeCount } from "./core/node-estimate";
// What the headless renderer stops one chart by: a build that passes a bound stops there, and the estimate refuses a chart before it is built.
export { NodeBudgetExceeded, withNodeBudget } from "./core/node-budget";
export { PREBUILD_ESTIMATE } from "./render/scene-limit";
export { sceneToSvg } from "./render/svg";
export { buildAgendaScene, AGENDA_MAX_CHAPTERS, SLIDE } from "./core/agenda";
export { buildHarveyBall, buildCheckbox, buildProcessFlow, buildTableScene, buildKpiTile } from "./core/elements";
export { sampleConfig, CHART_KINDS } from "./core/samples";
export { PALETTE, PALETTES, DEFAULT_STYLE } from "./core/style";
export { formatNumber, formatPercent, parseDateToken, cellReader, cagr } from "./core/format";
// Shared renderer geometry — the headless pptx renderer (skill/scripts/render-pptx.mjs)
// consumes these from the built lib instead of re-deriving them.
export {
  arrowheadBox,
  annularSectorPoints,
  symbolPoints,
  SYMBOL_PRESET,
  symbolPreset,
  dashKind,
  segmentShape,
} from "./core/geometry";
// The OOXML post-processor. pptxgenjs can write neither a real shape group nor
// a tag part, so the headless renderer (skill/scripts/render-pptx.mjs) runs its
// output through the same injector the add-in uses — one implementation, so a
// chart Claude generates opens in the pane exactly like one the pane drew.
export { injectGroupsAndTags, injectGroupsAndTagsToBytes } from "./render/ooxml";
export type { SlideDressing } from "./render/ooxml";
export { loadZipWriter } from "./render/zip-text";
// The fingerprint of a scene's nodes, which the add-in stamps on every chart it
// draws (`POWERCHART_SCENE`) and checks before it patches one in place. The
// headless renderer stamps the same value on the scene it draws, from this very
// function, so a deck it writes is one whose first edit in the pane can already
// be an in-place write rather than a full redraw.
export { sceneFingerprint } from "./core/scene-diff";
export type { ChartConfig, ChartData, ChartKind, Decorations, Series } from "./core/types";
export { drawsNoMarks, estimateOfficeShapes } from "./core/scene";
export { drawsNothing, noMarksReason, rowsMissing } from "./core/named-rows";
export { dataFault, partsCut, plainParts, valuesPastCategories, VALUE_ROWS } from "./core/config-parts";
export { scaleUnused } from "./core/chart";
export { tilemapGrid, tilemapUnmatched } from "./core/layout/tilemap-layouts";
export type { Scene, SceneNode } from "./core/scene";
