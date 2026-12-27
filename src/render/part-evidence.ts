/**
 * Is a shape named in a chart's parts tag one that chart demonstrably drew?
 *
 * The parts tag is read out of a deck the user may not have written, and its
 * ids were once trusted outright: a tag listing the id of an unrelated text box
 * made "Update chart" delete it, or write a bar's geometry onto it. The tag
 * cannot be authenticated, so the shape itself has to say it is the chart's.
 *
 * What it can say is its name. Every node the layouts emit carries a name, and
 * the live adders write it to the shape (`shape.name = n.name`), possibly with a
 * suffix when one node draws several shapes (`-f0`, `-e1`, `-edge`).
 *
 * THE TEST IS THE ENGINE'S NAME SHAPES, NOT THE NEW SCENE'S NAMES. An earlier
 * version compared against the stems of the scene being drawn NOW, and so left
 * every old part the redraw no longer draws on the slide as an orphan (totals or
 * CAGR switched off, a kind change, a legend that went, a removed title). What
 * Update must delete is what the OLD drawing contained, which the new scene
 * cannot name. So the grammar is every name any kind can emit.
 *
 * It is a CLOSED LIST OF SHAPES (`ENGINE_NAME_SHAPES`), not "a stem followed by
 * any segments". The looser grammar also claimed `header-bar`, `title-main`,
 * `body-text`, `p2-notes`, `legend-box` and the like, which are what people
 * call their own shapes. A shape is a stem and the segments that stem is really
 * given: `seg-<n>-<n>`, `tick-<n>-l`, `cagr-line`, `band-label-<n>`, `tile-<CODE>`.
 * `#` stands for an INDEX (digits: a category, a series, a loop counter), `%` for a
 * VALUE (anything `String(n)` prints for a finite number: `-1.5`, `0.25`, `1e+22`,
 * `1e-7`) and `@` for a tile-map region code (two to five capital letters), and
 * nothing else varies. The two number tokens come from an audit of every hole in a
 * name template in `src/core`: a tick, a gridline, a scatter group id and a day
 * number are read from the data and take its form (`gridline-0.2`, `legend-1e+22`);
 * every other hole is an index. The grammar test classifies every hole by its
 * expression and fails on one it has not been told about. Three things may follow ANY shape: the
 * live adders' suffix (`-f<n>` for a fan of wedges, `-e<n>` for an edge,
 * `-edge`, and the series suffix `-s<n>` the layouts add), and a small-multiples
 * panel's prefix (`p<n>-`).
 *
 * WHERE THE LIST COMES FROM, and why it cannot fall behind. It is the union of
 * (a) every name a sweep of the engine emits (every kind x every option in
 * `types.ts` x the special data rows x eight data scales, 1e-9 to 1e22, negative,
 * signed and fractional; `test/helpers/engine-node-names.ts`), plus a seeded
 * random mix of options, scales and sizes, (b) every kebab-case literal and every
 * name template in `src/core` (a name handed to a helper is found as well as a
 * `name:`), so a node the sweep never reaches is still on it, and (c) the names older versions of the add-in drew, read out of
 * the source's history, so a deck drawn by an older build still updates cleanly.
 * `test/part-evidence-grammar.test.ts` fails the day any of them stops matching.
 * AN ORPHAN IS WORSE THAN A REFUSED DELETE: when a name is in doubt, add it.
 *
 * A name PowerPoint gives itself ("TextBox 5", "Rectangle 12", "Picture 2",
 * "Google Shape;12;p3", a localized "Tekstfelt 4") or that a person typed with a
 * space or a capital first letter is outside the grammar, and is left alone. A
 * host that did not answer for the name is no evidence either, and the shape
 * stays.
 *
 * A SLIDE PLACEHOLDER IS NEVER A PART, whatever it is named: this add-in never
 * draws or tags one, so `drawnByEngine` refuses it by its type.
 *
 * THE NAME IS THE LAST LINE FOR A PART THAT NAMES NO CHART. Every part this build
 * draws on an ungrouped chart carries `POWERCHART_OWNER` (`owner-tags.ts`): the id
 * of the anchor that drew it and the nonce that anchor holds (`POWERCHART_DRAW`), as
 * `<id>:<nonce>`; the id alone could be reused by a chart landing on a freed id. A listed
 * part whose owner is the updating chart (both halves) is
 * its own whatever it is called, and one whose owner is another chart is never
 * deleted, whatever the list says. Only a part with NO owner tag is judged by its
 * name and the claims on it (`parts-named.ts`), and that is what is still open:
 *
 * RESIDUAL, legacy parts only (drawn by an older build, or by this one on a host
 * that refused the owner write, or left behind by a chart whose config write failed):
 * a forged tag that lists the untagged parts of a chart whose own parts tag is gone,
 * or a user shape named EXACTLY like an engine shape, can still be deleted when the
 * shape has no owner tag and no other chart's list names it. What matches is a short
 * list: the bare names (`title`, `footnote`, `baseline`, `timeline`, `trend`, `hole`,
 * `gridline`, `x-axis`, `y-axis`, `value-axis`, `secondary-axis`, `datamark`), and a
 * stem with the numbers the engine gives it (`row-1`, `step-2`, `bar-3`, `box-1`,
 * `group-1`, `body-1`, `header-1`, `label-1`, `series-1`, `line-1-2`). `line-1`,
 * `header-bar`, `title-main`, `x-axis-label`, `p2-notes` and `body-text` are not on it.
 * A shape the user adds afterwards has no owner tag and is in this residual too; a
 * part drawn by this build is not. Two identical lists over legacy parts are owned
 * by nobody and delete nothing; so is a list that overlaps another's in part.
 *
 * A NONCE ANOTHER SHAPE ON THE SLIDE ALSO HOLDS PROVES NOTHING. The nonce is deck content,
 * and a Ctrl+D copy carries it verbatim: a shape that takes a deleted original's id,
 * copies the nonce off the copy's anchor and lists the copy's parts would own them.
 * Update reads the draw tag of EVERY shape on the slide, once each and counted in one map
 * (linear in the shapes, not in charts times shapes), in the claims sync it already runs,
 * and when any other shape holds the updating anchor's nonce (or a read FAILS: an empty or
 * absent draw tag holds no nonce and is no reason to doubt) none of its
 * nonce-owned parts is deleted or rewritten: they are strays. The redraw mints a fresh nonce,
 * so the cost is one update: after a Ctrl+D of an ungrouped chart, the FIRST redraw of the
 * original leaves its old parts behind (and a title-only edit is no longer taken in place).
 * Only this slide is read: a duplicate pasted onto another slide is not seen.
 *
 * What owner tags do NOT close: a forger who can read the deck's tags and holds a copy of a
 * chart on ANOTHER slide (the nonce is no secret from them, only from a chart that merely
 * holds an id); a grouped
 * chart has no parts tag and so no owner tags; and the pasted parts of a Ctrl+D copy
 * name the original, so they are strays under the copy's redraw. The question is
 * asked closed: a read that fails, or a slide the host will not list, leaves the
 * chart's parts where they are.
 */
import { isPlaceholderShape } from "./chart-tags";
import { loadedValue } from "./office-proxy-read";

/** Longer than any name the engine emits; a longer one is not ours (and is not worth testing). */
const MAX_NAME_LENGTH = 256;

/**
 * Every shape name the engine emits, `#` a number and `@` a tile-map region code.
 * Panel prefix and suffix are not listed: see the header. Additions are
 * deliberate: a name wrongly here can delete a user's shape, and a name missing
 * from here leaves a shape behind on Update. The second is the worse of the two.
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
  "drop-value-# error-# error-cap-hi-# error-cap-lo-# fill-between-#-# footnote forecast-divider gantt-baseline-# " +
  "gauge-total glyph-#-# glyph-@-# grand-total grid-% gridline gridline-% gridline-y group-# group-label-# " +
  "harvey-fill harvey-ring header-# hole hole-label holiday-% kpi-arrow kpi-box kpi-delta kpi-label kpi-value " +
  "label-# label-#-# label-other leader-# leader-other legend-% legend-band legend-chip-% legend-label-# legend-label-0 " +
  "legend-less legend-max legend-min legend-more legend-nodata legend-nodata-label legend-step-# legend-swatch " +
  "legend-us legend-zero line-#-# line-#-#a line-#-#b line-#-#c line-#-s# marginal-x-# marginal-y-# marker-#-# mean-# median-# median-label-# " +
  "milestone-# month-# outlier-#-# owner-# period-# point-# progress-# quadrant-# quadrant-label-# quadrant-x " +
  "quadrant-y range-# remark-# row-# row-total-# row-total-bg-# rule-bottom rule-header rule-top rule-total " +
  "secondary-axis section-# seg-#-# series-# series-label series-label-# size-legend-# size-legend-label-# slice-# slice-other " +
  "slope-left-# slope-rail-# slope-right-# spacer-bridge-# spark-#-# spark-end-# spark-fill-#-#-# spark-label " +
  "spark-last-# spark-max-# spark-min-# spoke-# stage-# stage-label-#-# stage-value-# stem-#-# step-# step-label-# " +
  "summary-# summary-cap-a-# summary-cap-b-# target-# target-gap-# target-gap-label-# tick-% tick-plate-% tick-%-l tick-%-r " +
  "tile-# tile-#-label tile-#-value tile-@ tile-code-# tile-code-@ tile-value-# tile-value-@ tilemap-error timeline " +
  "title today-label today-line total-# total-#-s# trajectory-# trajectory-head-# trend trend-seg-# trend-stats " +
  "value-axis value-axis-title value-line value-line-# value-line-label value-line-label-# value-line-plate-# variance-bar-# " +
  "variance-label-# variance-zero violin-# waffle-big-pct waffle-cell-# weekday-# weekend-% whisker-hi-# " +
  "whisker-lo-# wick-# x-axis x-line y-axis y-axis-line y-line"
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

/** One anchored pattern: optional panel prefix, one shape, optional suffix. Each alternative is a literal with number runs, so it is linear. */
const ENGINE_NAME = new RegExp(
  `^(?:p\\d+-)?(?:${ENGINE_NAME_SHAPES.map(shapePattern).join("|")})(?:-(?:[efs]\\d+|edge))?$`,
);

/** True when `name` is one of the shapes the engine emits. */
export function isEngineName(name: string): boolean {
  return name.length <= MAX_NAME_LENGTH && ENGINE_NAME.test(name);
}

/**
 * True when the shape's loaded name is one the engine's naming grammar produces
 * AND it is not a slide placeholder. The add-in never draws or tags a
 * placeholder (see `isPlaceholderShape`), so one in a parts list is the deck
 * lying, and a placeholder's name is as settable as any other. (A placeholder's draw
 * tag IS read, to count a nonce it holds: `readPlaceholderDraws` in `parts-named.ts`.)
 */
export function drawnByEngine(shape: { name?: string } | undefined): boolean {
  if (!shape) return false;
  if (isPlaceholderShape(shape as PowerPoint.Shape)) return false;
  const name = loadedValue(() => shape.name);
  return typeof name === "string" && isEngineName(name);
}
