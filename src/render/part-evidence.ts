/**
 * Is a shape named in a chart's parts tag one that chart demonstrably drew?
 *
 * The parts tag is read out of a deck the user may not have written and cannot be authenticated (a tag listing an unrelated text
 * box's id must not make "Update chart" delete it), so the shape itself has to say it is the chart's. What it can say is its
 * name: every node the layouts emit carries one, possibly with a suffix when a node draws several shapes.
 *
 * The test is the engine's name grammar, not the names of the scene being drawn NOW: Update must delete what the OLD drawing
 * contained (totals switched off, a kind change, a removed title), which the new scene cannot name. The grammar is a CLOSED LIST
 * of shapes (`ENGINE_NAME_SHAPES`), not "a stem followed by any segments", which would also claim what people call their own
 * shapes (`header-bar`, `title-main`, `body-text`). `#` stands for an index (digits), `%` for a value (anything `String(n)`
 * prints for a finite number: `-1.5`, `1e+22`, `1e-7`) and `@` for a tile-map region code (two to five capital letters). Any
 * shape may be followed by the live adders' suffix (`-u<n>`, `-f<n>`, `-e<n>`, `-edge`, and the layouts' series suffix `-s<n>`) and
 * preceded by a small-multiples panel prefix (`p<n>-`).
 *
 * The list is the union of (a) every name a sweep of the engine emits (`test/helpers/engine-node-names.ts`), (b) every kebab-case
 * literal and name template in `src/core`, and (c) the names older builds drew, so a deck from an older build still updates
 * cleanly. `test/part-evidence-grammar.test.ts` fails the day any of them stops matching. An orphan is worse than a refused
 * delete: when a name is in doubt, add it.
 *
 * A name PowerPoint gives itself ("TextBox 5", "Picture 2", a localized "Tekstfelt 4") or that a person typed with a space or a
 * capital first letter is outside the grammar and left alone, and so is a shape whose name the host did not answer. A slide
 * placeholder is never a part whatever it is named: the add-in never draws or tags one, so `drawnByEngine` refuses it by type.
 *
 * The name is the last line for a part that names no chart. Every part this build draws on an ungrouped chart carries
 * `POWERCHART_OWNER` (`owner-tags.ts`): `<id>:<nonce>`, the anchor's id and the nonce it holds in `POWERCHART_DRAW` (the id alone
 * could be reused by a chart landing on a freed id). A listed part owned by the updating chart is its own whatever it is called;
 * one owned by another chart is never deleted, whatever the list says. Only a part with NO owner tag is judged by its name and
 * the claims on it (`parts-named.ts`).
 *
 * RESIDUAL, legacy parts only (drawn by an older build, by this one on a host that refused the owner write, or left behind by a
 * chart whose config write failed): a forged tag that lists the untagged parts of a chart whose own parts tag is gone, or a user
 * shape named EXACTLY like an engine shape (`title`, `footnote`, `baseline`, `row-1`, `bar-3`, `line-1-2`, ...), can still be
 * deleted when the shape has no owner tag and no other chart's list names it. A shape the user adds afterwards is in this
 * residual too. Two identical lists over legacy parts are owned by nobody and delete nothing; so is a list that overlaps
 * another's in part.
 *
 * A nonce another shape on the slide also holds proves nothing: the nonce is deck content and a Ctrl+D copy carries it verbatim,
 * so a shape that takes a deleted original's id and copies the nonce off the copy's anchor would own the copy's parts. Update
 * reads the draw tag of every shape on the slide (once each, counted in one map, so linear), and when any other shape holds the
 * updating anchor's nonce, or a read FAILS (an empty or absent draw tag is no reason to doubt), none of its nonce-owned parts is
 * deleted or rewritten: they are strays. The redraw mints a fresh nonce, so after a Ctrl+D of an ungrouped chart the first
 * redraw of the original leaves its old parts behind (and a title-only edit is no longer taken in place). Only this slide is
 * read: a duplicate pasted onto another slide is not seen.
 *
 * Owner tags do NOT close: a forger who can read the deck's tags and holds a copy of a chart on ANOTHER slide; a grouped chart
 * (it has no parts tag, so no owner tags); and the pasted parts of a Ctrl+D copy, which name the original and so are strays under
 * the copy's redraw. The question is asked closed: a read that fails, or a slide the host will not list, leaves the parts alone.
 */
import { isPlaceholderShape } from "./chart-tags";
import { loadedValue } from "./office-proxy-read";

/** Longer than any name the engine emits; a longer one is not ours (and is not worth testing). */
const MAX_NAME_LENGTH = 256;

/**
 * Every shape name the engine emits (tokens as in the header; panel prefix and suffix are not listed). A name wrongly here can
 * delete a user's shape; a name missing leaves a shape behind on Update, which is the worse of the two.
 */
export const ENGINE_NAME_SHAPES: readonly string[] = (
  "agenda-hl-# agenda-item-# agenda-num-# agenda-rule agenda-title area-#-#-# axis-break axis-break-hi " +
  "axis-break-lo band-# band-label-# band-max band-min band-plate-# band-ribbon-#-# bar-# bar-#-# bar-label-# baseline body-# box-# " +
  "bracket-# bracket-label-# bracket-tick-a-# bracket-tick-b-# breakout-conn-# breakout-conn-0 breakout-conn-1 " +
  "breakout-label-# breakout-seg-# bump-#-# bump-label-l-# bump-label-r-# bump-marker-#-# cagr-head cagr-label " +
  "cagr-line callout-box-# callout-tail-# callout-text-# cap-hi-# cap-lo-# category-# cell-# cell-#-# cell-sign-# cell-sign-#-# cell-hb-#-# " +
  "cell-hb-ring-#-# cell-label-#-# cell-text-#-# cell-trend-#-# check-box check-glyph col-# col-#-# col-head-# " +
  "col-total-# col-total-bg-# color-legend-# color-legend-max color-legend-min color-legend-title combo-label-#-# " +
  "combo-line-#-# combo-marker-#-# combo-series-label-# connector-# connector-#-# connector-#-#n conversion-# datamark dendro-h " +
  "dendro-v dep-h-# dep-head-# dep-v-# diff-head diff-label diff-level diff-level-to diff-line dot-#-# drop-# drop-label-# " +
  "empty-bridge-# " +
  "drop-value-# error-# error-cap-hi-# error-cap-lo-# fill-between-#-# footnote forecast-divider gantt-baseline-# " +
  "gauge-total glyph-#-# glyph-@-# grand-total grid-% gridline gridline-% gridline-y group-# group-label-# " +
  "harvey-fill harvey-ring header-# hole hole-label holiday-% kpi-arrow kpi-box kpi-delta kpi-label kpi-value " +
  "label-# label-#-# label-other label-plate-# label-plate-#-s# leader-# leader-other legend-% legend-band legend-chip-% legend-chip-band legend-chip-us legend-label-# legend-label-0 " +
  "legend-less legend-max legend-min legend-more legend-nodata legend-nodata-label legend-step-# legend-swatch " +
  "legend-us legend-zero line-#-# line-#-#a line-#-#b line-#-#c line-#-s# marginal-x-# marginal-y-# marker-#-# mean-# median-# median-label-# " +
  "milestone-# month-# outlier-#-# owner-# period-# point-# progress-# quadrant-# quadrant-label-# quadrant-x " +
  "quadrant-y range-# remark-# row-# row-total-# row-total-bg-# rule-bottom rule-header rule-top rule-total " +
  "secondary-axis section-# seg-#-# series-# series-fill-# series-label series-label-# size-legend-# size-legend-label-# slice-# slice-other " +
  "slope-left-# slope-rail-# slope-right-# spacer-bridge-# spark-#-# spark-end-# spark-fill-#-#-# spark-label " +
  "spark-last-# spark-lone-#-# spark-max-# spark-min-# spoke-# stage-# stage-label-#-# stage-value-# stem-#-# step-# step-label-# " +
  "summary-# summary-cap-a-# summary-cap-b-# target-# target-gap-# target-gap-label-# tick-% tick-plate-% tick-%-l tick-%-r " +
  "tile-# tile-#-label tile-#-value tile-@ tile-code-# tile-code-@ tile-value-# tile-value-@ tilemap-error timeline " +
  "title today-label today-line total-# total-#-s# trajectory-# trajectory-head-# trend trend-seg-# trend-stats " +
  "value-axis value-axis-title value-line value-line-# value-line-label value-line-label-# value-line-plate-# variance-bar-# " +
  "variance-label-# variance-zero violin-# waffle-big-pct waffle-cell-# weekday-# weekend-% whisker-hi-# " +
  "whisker-lo-# wick-# x-axis x-line y-axis y-axis-line y-line"
).split(" ");

/**
 * Those of them that an element or an agenda slide draws and no chart does, and a table's shaded cell, which a heatmap calls the same:
 * loose shapes with these names are no sign of a chart (`chartPiecesLeft`).
 */
const ELEMENT_NAME_SHAPES: readonly string[] = (
  "agenda-hl-# agenda-item-# agenda-num-# agenda-rule agenda-title harvey-fill harvey-ring check-box check-glyph step-# step-label-# " +
  "kpi-arrow kpi-box kpi-delta kpi-label kpi-value rule-bottom rule-header rule-top rule-total cell-#-# cell-hb-#-# cell-hb-ring-#-# " +
  "cell-text-#-# cell-trend-#-#"
).split(" ");

/** The engine's own tokens, as the regular expressions they stand for. */
const TOKEN: Record<string, string> = {
  "#": "\\d+",
  "%": "-?\\d+(?:\\.\\d+)?(?:e[+-]\\d+)?",
  "@": "[A-Z]{2,5}",
};

const shapePattern = (shape: string): string =>
  shape
    .split(/([#%@])/)
    .map((part) =>
      part === "#" || part === "%" || part === "@" ? TOKEN[part] : part.replace(/[.*+?^${}()|[\]\\]/g, "\\$&"),
    )
    .join("");

/**
 * One anchored pattern for a list of shapes, as the HOST holds them: optional panel prefix, one shape, and the suffix of a node drawn
 * as several shapes (a half-filled Harvey ball is `harvey-fill-u0` or `-f0` and on). Each alternative is a literal with number runs, so
 * matching is linear.
 */
const drawnNames = (shapes: readonly string[]): RegExp =>
  new RegExp(`^(?:p\\d+-)?(?:${shapes.map(shapePattern).join("|")})(?:-(?:[efsu]\\d+|edge))?$`);

/** The node a shape on the slide was drawn for, by name: a wedge's fan, a polygon's edges and a slice's outline carry its name and a suffix. */
export const nodeNameOf = (shapeName: string): string => shapeName.replace(/-(?:[efu]\d+|edge)$/, "");

const ENGINE_NAME = drawnNames(ENGINE_NAME_SHAPES);
const ELEMENT_NAME = drawnNames(ELEMENT_NAME_SHAPES);

/** True when `name` is one an element draws (`ELEMENT_NAME_SHAPES`). */
export const isElementName = (name: string): boolean => name.length <= MAX_NAME_LENGTH && ELEMENT_NAME.test(name);

/** True when `name` is one of the shapes the engine emits. */
export function isEngineName(name: string): boolean {
  return name.length <= MAX_NAME_LENGTH && ENGINE_NAME.test(name);
}

/**
 * True when the shape's loaded name is one the engine's grammar produces AND it is not a slide placeholder (the add-in never
 * draws one, and a placeholder's name is as settable as any other).
 */
export function drawnByEngine(shape: { name?: string } | undefined): boolean {
  if (!shape) return false;
  if (isPlaceholderShape(shape as PowerPoint.Shape)) return false;
  const name = loadedValue(() => shape.name);
  return typeof name === "string" && isEngineName(name);
}
