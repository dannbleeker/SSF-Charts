import { drawsNoMarks, type Scene } from "../core/scene";
import { noMarksReason } from "../core/layout/scatter";
import type { ChartConfig } from "../core/types";
import type { StringKey } from "./i18n";

/**
 * The sentence for a chart that draws no mark (`drawsNoMarks`: only its title, axes and the like), or null for one that
 * does. The headless renderer refuses such a chart on the same test, so the pane and the skill say it of the same charts.
 * Where the config can say why (a scatter or bubble chart without rows named X and Y), the sentence says so.
 */
/** The notes of an Insert or an Update that found nothing to draw in the PANE's chart: false as soon as the pane draws marks. */
export const NO_MARKS_NOTES_OF_THE_PANE: StringKey[] = [
  "Nothing was drawn — the chart has no values to draw.",
  "Nothing was drawn — a scatter or bubble chart needs rows named X and Y.",
  "Nothing to update — the chart has no values to draw. The chart on the slide is unchanged.",
  "Nothing to update — a scatter or bubble chart needs rows named X and Y. The chart on the slide is unchanged.",
];

export function noMarksSentence(
  what: "drawn" | "update" | "explode",
  scene: Scene,
  cfg: ChartConfig,
): StringKey | null {
  if (!drawsNoMarks(scene)) return null;
  const xy = noMarksReason(cfg) === "needs-xy-rows";
  const key: Record<typeof what, [StringKey, StringKey]> = {
    drawn: [
      "Nothing was drawn — the chart has no values to draw.",
      "Nothing was drawn — a scatter or bubble chart needs rows named X and Y.",
    ],
    update: [
      "Nothing to update — the chart has no values to draw. The chart on the slide is unchanged.",
      "Nothing to update — a scatter or bubble chart needs rows named X and Y. The chart on the slide is unchanged.",
    ],
    explode: [
      "Nothing to explode — the chart has no values to draw.",
      "Nothing to explode — a scatter or bubble chart needs rows named X and Y.",
    ],
  };
  return key[what][xy ? 1 : 0];
}
