import type { ChartConfig } from "../types";

/**
 * think-cell's Segment Order: the order series are stacked in within category
 * `c`, as indices into `series`. "sheet" (and an absent setting) is the datasheet
 * order, "reverse" its reverse, and "ascending" / "descending" rank the series by
 * THEIR VALUE IN THIS CATEGORY — so the order can differ from one category to the
 * next. A blank cell ranks as 0, and ties keep their datasheet order.
 *
 * ONE function for every kind that stacks (the columns, the Marimekko, the area),
 * so the setting cannot mean something different on each.
 */
export function segmentOrder(
  setting: ChartConfig["segmentOrder"],
  series: { values: (number | null | undefined)[] }[],
  c: number,
): number[] {
  const order = series.map((_, i) => i);
  if (setting === "reverse") order.reverse();
  else if (setting === "ascending" || setting === "descending") {
    const sign = setting === "ascending" ? 1 : -1;
    order.sort((a, b) => sign * ((series[a].values[c] ?? 0) - (series[b].values[c] ?? 0)));
  }
  return order;
}
