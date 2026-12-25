/**
 * Office.js renderer: draws a scene as native, individually editable
 * PowerPoint shapes on the current slide, then groups them.
 *
 * This is the same output strategy as think-cell/UpSlide-style tools —
 * charts stay fully editable in PowerPoint (every bar and label is a shape),
 * rather than being pasted as pictures or opaque OLE charts.
 *
 * Requires PowerPointApi 1.10, the manifest floor: a host below it cannot install the
 * add-in, so grouping (1.8) and shape rotation (1.10) are there on every host that runs
 * this. The per-version gates in `host-support` stay as a guard, not as a fallback path.
 *
 * THIS FILE IS THE PUBLIC FAÇADE. The renderer was one 15,700-line file; it now
 * lives in the modules below, and everything it used to export is re-exported
 * from here so no caller changes. Each module's own header says what it holds.
 * Listed bottom-up: a module imports only from the ones above it, which
 * `test/import-cycles.test.ts` holds.
 *
 *   Foundations   chart-tags, render-types, run-state, run-stop
 *   Host calls    host-run (syncs, `step`), host-support (capability gates),
 *                 host-timing (deadlines), host-deadline (`withTimeout`)
 *   Slides        deck-slides, slide-size, deck-scan, named-shape
 *   Drawing       shape-draw (one node), frame-origin, render-shapes (batches),
 *                 slide-image, slide-shapes, pptx-insert
 *   Selection     selection-read, selection
 *   Grouping      shape-evidence, group-members, chart-shapes, tag-binding,
 *                 group-reread, ungrouped-fallback, group-tag, settle
 *   Operations    in-place, insert-chart, update-chart
 *   Deck-wide     deck-reconcile, demo-deck, probe-context, deck-style,
 *                 host-environment
 *
 * Module-level state (caches, generation counters, the test resets) lives in
 * exactly one module each; the façade holds none.
 *
 * `host-probe.ts` and `experiments.ts` import from HERE, not from the modules:
 * tests mock this path, and the probe must see the same functions they do.
 */

/**
 * RE-EXPORTED, so the move cost no call site anything.
 *
 * `errorText` and `stepOf` are imported from here by `app.ts` and
 * `selftest.ts`, and `trimDebugInfo` by `web-host.test.ts`. Rewriting those
 * imports would put behaviour-shaped churn in a commit whose whole claim is
 * that nothing changed. They can move later, one caller at a time, against a
 * green gate.
 */
export { errorText, stepOf, trimDebugInfo } from "./office-error-text";
export {
  syncsSoFar,
  resetSyncCount,
  _ppRunForTest,
  syncsOf,
  isGroupReadRefusal,
  _setGroupReadRefusedForTest,
  groupReadHasBeenRefused,
} from "./host-run";
export type { InsertOptions, EditTarget, UpdatedTargets, InsertPhase } from "./render-types";
export {
  CHART_TAG,
  CHART_PARTS_TAG,
  CHART_OWNER_TAG,
  CHART_DRAW_TAG,
  CHART_ORIGIN_TAG,
  CHART_SCENE_TAG,
  DEMO_SLOT_TAG,
} from "./chart-tags";
export {
  forgetNamedShape,
  namedShape,
  refreshNamedShapeFromDeck,
  _resetNamedShapeForTest,
  _rememberNamedShapeForTest,
} from "./named-shape";
export {
  deadlinesFired,
  _resetDeadlinesFiredForTest,
  lastLateSync,
  lastLateSyncSeq,
  lastLateSyncOwner,
  RASTERISE_OP,
  lastStall,
  _setLastStallForTest,
  stallShape,
  idleSinceLastAnswer,
  _resetStallContextForTest,
  onLateSync,
  waitForLateSync,
  isTimeout,
} from "./host-deadline";
export type { StallContext } from "./host-deadline";
export {
  replacedShapeCount,
  VISIBLE_SLIDE_KEY,
  slideKeyFor,
  shapesDrawnOn,
  hostFrictionCounts,
  wreckageOf,
  untouchedOf,
  agendaSlidesOf,
  mayNotMatchOf,
  takeUnnamedUntaggedInsert,
  takeUnnamedInsertLeft,
  takePictureRefused,
} from "./run-state";
export type { UpdateWreckage, UnnamedInsertVerdict, MayNotMatchInfo } from "./run-state";
export {
  _setBatchTimeoutForTest,
  _setSelectionTimeoutForTest,
  _setSlideSizeTimeoutForTest,
  _setSlideExportTimeoutForTest,
  _setDocumentFileTimeoutForTest,
  _setCountSettleDelayForTest,
  _setViewSettleForTest,
  VIEW_SETTLE_MS,
  READBACK_PAGE,
  _setReadbackTimeoutForTest,
  readbackTimeoutMs,
  deckStyleTimeoutMs,
  rasteriseTimeoutMs,
} from "./host-timing";
export { viewSettleStats, withoutViewSettle, unrelatedToStop, unwinding, _resetViewSettleForTest } from "./view-settle";
export { insertSceneIntoSlide, addSlideForChart, addSlideForChartOutcome, insertAgendaSlides } from "./insert-chart";
export { updateChartInSlide, updateChartsInSlides } from "./update-chart";
export { targetWithNoTagResult, afterSettle } from "./update-answer";
export { deleteShapesById } from "./shape-sweep";
export {
  slideOccupancy,
  MAX_ADD_RETRY_ROUNDS,
  slideCount,
  settleCountReads,
  settledSlideCount,
  deckSlideIds,
  slotTaggedSlideIds,
  scratchSlideIdByPosition,
  addScratchSlide,
  deleteSlideById,
  deleteTrailingSlides,
} from "./deck-slides";
export { requestStop, resetStop, isStopRequested, isStopped, asStopped, untilStopped } from "./run-stop";
export {
  deckIdForSelectedSlide,
  loadChartFromSelection,
  loadChartFromTarget,
  readInsertSelection,
  getSelectionBounds,
  listChartsInSelection,
  getSlideShapeBounds,
  readSelectedSlideId,
} from "./selection-read";
export type { InsertSelection } from "./selection-read";
export { scanIsComplete, scanGap, listChartsInDeck } from "./deck-scan";
export { frameOriginAt } from "./frame-origin";
export { takeBackAddedSlide, takeChartWentToTheSelectedSlide, slideAppearsInDeck } from "./own-slide";
export type { OwnSlideFate } from "./own-slide";
export { chartsOnSlide, sameConfigText, shapesOfGroupedChart } from "./chart-on-slide";
export type { ChartsOnSlide } from "./chart-on-slide";
export type { DeckScan, SlideInventory } from "./deck-scan";
export { DEMO_SHAPE_BUDGET, wantsAutoPicture, insertDemoDeck } from "./demo-deck";
export type { DemoResult, DemoReport, DemoItem, DemoRunOptions } from "./demo-deck";
export { mintBindingId } from "./tag-binding";
export { moveShapeBy, resizeShapeBy, readChartShapes } from "./chart-shapes";
export { anchorIsPicture } from "./parts-list-kept";
export { removeOldChartIfBack } from "./old-chart-back";
export { chartPiecesLeft } from "./pieces-left";
export type { ChartReading } from "./chart-shapes";
export { nameMatchIsACandidate } from "./settle";
export {
  requirementSets,
  marksThisHostWillDrop,
  canInsertPicture,
  canInsertSlidesFromBase64,
  canSelectShapes,
  canWatchSelection,
  isPowerPointHost,
} from "./host-support";
export { roundEnvironment, traceEnvironment, enableExtendedErrorLogging } from "./host-environment";
export type { RoundEnvironment } from "./host-environment";
export {
  ScratchSlideUnavailable,
  withProbeContext,
  GRID_COLS,
  GRID_PITCH,
  GRID_CELL,
  gridFootprint,
  timeShapeRounds,
} from "./probe-context";
export type { ProbeContext, ShapeRound, ShapeRoundSeries } from "./probe-context";
export {
  _setBlankReReadDelayForTest,
  snapshotAddedSlides,
  readAddedSlides,
  newRunId,
  runIdMark,
  runIdsSince,
  enrichSnapshots,
  untaggedIndices,
  applyReconcilePlan,
  reconcileDeck,
} from "./deck-reconcile";
export type { ReconcileOutcome } from "./deck-reconcile";
export { _setRasterGapForTest, rasterGap, slideImageBase64, slideShots } from "./slide-image";
export type { SlideShot } from "./slide-image";
export { _setReReadRetryDelayForTest, reReadWaitMs } from "./group-reread";
export {
  _setDeckInsertPerSlideForTest,
  chartOnItsOwnSlideAsFile,
  insertSlidesFromPptx,
  replaceSlideWithDeck,
} from "./pptx-insert";
export type { SwapOutcome } from "./pptx-insert";
export {
  showSlide,
  awaitSelectedChart,
  selectionLadder,
  selectShape,
  clearShapeSelection,
  dropShapeSelection,
  withSlideDeselected,
} from "./selection";
export type { SelectionWait, LadderRung } from "./selection";
export { _lateSlideExportForTest, _resetSlideSizeCache, slideSize } from "./slide-size";
export type { SlideSizeSource, SlideSize } from "./slide-size";
export { SHAPES_PER_SYNC, needsPreGroupRefresh } from "./render-shapes";
export { shapeGeometryByName, slideShapeList, slideShapeNames, slideHoldsOnlyChart } from "./slide-shapes";
export { chooseGroupMembers, positionalGuessNamesOurs } from "./group-members";
export type { GroupMembers } from "./group-members";
export { rawRead } from "./shape-evidence";
export type { SeenOnTheSlide, RawShape, HostEvidence } from "./shape-evidence";
export { keepResizedSize } from "./in-place";
export { applyNodeInPlace } from "./shape-draw";
export {
  readDeckStyle,
  replayDeckStyleVerdict,
  _resetDeckStyleVerdictForTest,
  warmCustomXmlSurface,
  readDeckStyleWithReason,
  writeDeckStyle,
  loadThemePalette,
} from "./deck-style";
