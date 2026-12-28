import { drawsNothing, noMarksReason } from "../core/named-rows";
import type { Scene } from "../core/scene";
import type { ChartConfig } from "../core/types";
import type { StringKey } from "./i18n";

/**
 * The sentence for a chart that draws no mark (`drawsNothing`: only its title, axes and the like), or null for one that
 * does. The headless renderer refuses such a chart on the same test, so the pane and the skill say it of the same charts.
 * Where the config can say why (a scatter, bubble or candlestick chart without the rows it reads by name), the sentence says so.
 */
export function noMarksSentence(
  what: "drawn" | "update" | "explode",
  scene: Scene,
  cfg: ChartConfig,
): StringKey | null {
  if (!drawsNothing(scene, cfg)) return null;
  const why = noMarksReason(cfg);
  const key: Record<typeof what, [StringKey, StringKey, StringKey]> = {
    drawn: [
      "Nothing was drawn — the chart has no values to draw.",
      "Nothing was drawn — a scatter or bubble chart needs rows named X and Y.",
      "Nothing was drawn — a candlestick chart needs rows named Open, High, Low and Close.",
    ],
    update: [
      "Nothing to update — the chart has no values to draw. The chart on the slide is unchanged.",
      "Nothing to update — a scatter or bubble chart needs rows named X and Y. The chart on the slide is unchanged.",
      "Nothing to update — a candlestick chart needs rows named Open, High, Low and Close. The chart on the slide is unchanged.",
    ],
    explode: [
      "Nothing to explode — the chart has no values to draw.",
      "Nothing to explode — a scatter or bubble chart needs rows named X and Y.",
      "Nothing to explode — a candlestick chart needs rows named Open, High, Low and Close.",
    ],
  };
  return key[what][why === "needs-xy-rows" ? 1 : why ? 2 : 0];
}

/** The notes of an Insert or an Update that found nothing to draw in the PANE's chart: false as soon as the pane draws marks. */
export const NO_MARKS_NOTES_OF_THE_PANE: StringKey[] = [
  "Nothing was drawn — the chart has no values to draw.",
  "Nothing was drawn — a scatter or bubble chart needs rows named X and Y.",
  "Nothing to update — the chart has no values to draw. The chart on the slide is unchanged.",
  "Nothing to update — a scatter or bubble chart needs rows named X and Y. The chart on the slide is unchanged.",
  "Nothing was drawn — a candlestick chart needs rows named Open, High, Low and Close.",
  "Nothing to update — a candlestick chart needs rows named Open, High, Low and Close. The chart on the slide is unchanged.",
];
