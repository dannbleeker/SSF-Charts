import type { ChartKind } from "../core/types";

/**
 * What a number counts along. `line`: the lines of a combo, which the engine counts apart from its columns (`series`
 * there). `legend`: a legend's keys, which are the series, and on a combo its columns and then its lines.
 */
export type Axis = "series" | "category" | "line" | "legend";

/**
 * One shape of the node names a label nudge can be keyed on (`labelOffsets`). `re` captures alternating literals and
 * numbers (literal, number, literal, ..., literal), and `axes` says what each number counts along (null: a counter of
 * something else, which a grid edit does not move). `kinds` limits the rule to the kinds whose layouts emit the name
 * with this meaning: the same name is a series in one kind and a group or a category in another.
 */
interface NodeName {
  re: RegExp;
  axes: (Axis | null)[];
  kinds?: ChartKind[];
}

/**
 * The names are the engine's (the `name:` of each text node in `core/layout`). A key of any other shape is left as it
 * is. The first rule that matches the key and admits the chart's kind decides.
 */
const NODE_NAMES: NodeName[] = [
  // Scatter and bubble legend a group (a value of the "Group" row), a boxplot a "| group" suffix of the series
  // names: neither is a row of the grid.
  { re: /^(legend(?:-chip)?-)(\d+)()$/, axes: [null], kinds: ["scatter", "bubble", "boxplot"] },
  // A waffle legends its categories.
  { re: /^(legend-(?:chip|label)-)(\d+)()$/, axes: ["category"], kinds: ["waffle"] },
  { re: /^((?:label|seg|marker|stem)-)(\d+)(-)(\d+)()$/, axes: ["series", "category"] },
  // A stacked waterfall's segment label: category, then the series the segment is of. A combo's columns may be a waterfall.
  { re: /^(label-)(\d+)(-s)(\d+)()$/, axes: ["category", "series"], kinds: ["waterfall", "combo"] },
  // A gantt's "Column" figures are numbered by the column's place among those drawn, then by task.
  { re: /^(col-)(\d+)(-)(\d+)()$/, axes: [null, "category"], kinds: ["gantt"] },
  { re: /^((?:col-head|bracket-label)-)(\d+)()$/, axes: [null], kinds: ["gantt"] },
  // A gantt's gutter columns, one text a task.
  { re: /^((?:owner|remark)-)(\d+)()$/, axes: ["category"], kinds: ["gantt"] },
  // `li` counts the lines of a combo, not the series.
  { re: /^(combo-label-)(\d+)(-)(\d+)()$/, axes: ["line", "category"] },
  { re: /^(combo-series-label-)(\d+)()$/, axes: ["line"] },
  {
    re: /^((?:label|category|median-label|variance-label|stage-value|target-gap-label)-)(\d+)()$/,
    axes: ["category"],
  },
  // `sN` is the position of the stack, not a series.
  { re: /^(total-)(\d+)(-s\d+|)$/, axes: ["category"] },
  { re: /^(stage-label-)(\d+)(-)(\d+)()$/, axes: ["category", null] },
  // Counted along the datasheet's rows and columns, in the kinds that emit them. A heatmap's rows are the series.
  { re: /^(bar-label-)(\d+)()$/, axes: ["category"], kinds: ["gantt"] },
  { re: /^((?:col|col-total)-)(\d+)()$/, axes: ["category"], kinds: ["heatmap"] },
  { re: /^((?:row|row-total)-)(\d+)()$/, axes: ["series"], kinds: ["heatmap"] },
  { re: /^(cell-label-)(\d+)(-)(\d+)()$/, axes: ["series", "category"], kinds: ["heatmap"] },
  // A cascade's group label is numbered by the stage the group starts at.
  { re: /^((?:drop-label|drop-value|group-label)-)(\d+)()$/, axes: ["category"], kinds: ["cascade"] },
  { re: /^(tile-)(\d+)(-(?:label|value))$/, axes: ["category"], kinds: ["treemap"] },
  { re: /^(conversion-)(\d+)()$/, axes: ["category"], kinds: ["funnel"] },
  { re: /^(breakout-label-)(\d+)()$/, axes: ["category"] },
  { re: /^(period-)(\d+)()$/, axes: ["category"], kinds: ["line"] },
  { re: /^(slope-(?:left|right)-)(\d+)()$/, axes: ["series"], kinds: ["line"] },
  { re: /^(bump-label-[lr]-)(\d+)()$/, axes: ["series"], kinds: ["line"] },
  // Counted by something that is neither a row nor a column (a group, a name's rank in the gutter, a
  // flank header, a tick, a size-legend step, a place in a list: see `renumberListed`): an edit to the grid renumbers none of them.
  { re: /^(group-label-)(\d+)()$/, axes: [null], kinds: ["treemap", "sunburst"] },
  {
    re: /^((?:value-line-label|callout-text|band-label|series-label|header|tick|size-legend-label)-)(\d+)((?:-[lr])?)$/,
    axes: [null],
  },
  { re: /^((?:legend|legend-chip)-)(\d+)()$/, axes: ["legend"] },
];

/** The axis each number of a nudge key counts along for a chart of `kind`, or null when the key is not one of the engine's shapes. */
export function nameAxes(kind: ChartKind, key: string): { m: RegExpExecArray; axes: (Axis | null)[] } | null {
  for (const { re, axes, kinds } of NODE_NAMES) {
    if (kinds && !kinds.includes(kind)) continue;
    const m = re.exec(key);
    if (m) return { m, axes };
  }
  return null;
}

/** Which axis each number of a nudge key follows for a chart of `kind`; null when the key is not a shape the engine emits. */
export const nudgeAxes = (kind: ChartKind, key: string): (Axis | null)[] | null => nameAxes(kind, key)?.axes ?? null;
