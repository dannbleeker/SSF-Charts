import { drawsNothing, noMarksReason, type NoMarksReason } from "../core/named-rows";
import type { Scene } from "../core/scene";
import type { ChartConfig } from "../core/types";
import { t, tn, type StringKey } from "./i18n";

/** Why a chart draws no mark: a table without the rows its kind reads by name, or no values. */
export type WhyNothing = NoMarksReason | "no-values";
export const whyNothing = (cfg: ChartConfig): WhyNothing => noMarksReason(cfg) ?? "no-values";

/** Every sentence there is for a reason: of one chart, by what was asked for, and of the charts of a batch, alone and as a clause. */
interface Said {
  drawn: StringKey;
  update: StringKey;
  explode: StringKey;
  batch: [one: StringKey, many: StringKey];
  clause: [one: StringKey, many: StringKey];
}
const SAID: Record<WhyNothing, Said> = {
  "no-values": {
    drawn: "Nothing was drawn — the chart has no values to draw.",
    update: "Nothing to update — the chart has no values to draw. The chart on the slide is unchanged.",
    explode: "Nothing to explode — the chart has no values to draw.",
    batch: [
      "Nothing was drawn for 1 chart — it has no values to draw.",
      "Nothing was drawn for {n} charts — they have no values to draw.",
    ],
    clause: ["1 has no values to draw", "{n} have no values to draw"],
  },
  "needs-xy-rows": {
    drawn: "Nothing was drawn — a scatter or bubble chart needs rows named X and Y.",
    update:
      "Nothing to update — a scatter or bubble chart needs rows named X and Y. The chart on the slide is unchanged.",
    explode: "Nothing to explode — a scatter or bubble chart needs rows named X and Y.",
    batch: [
      "Nothing was drawn for 1 chart — a scatter or bubble chart needs rows named X and Y.",
      "Nothing was drawn for {n} charts — a scatter or bubble chart needs rows named X and Y.",
    ],
    clause: [
      "1 is a scatter or bubble chart without rows named X and Y",
      "{n} are scatter or bubble charts without rows named X and Y",
    ],
  },
  "needs-price-rows": {
    drawn: "Nothing was drawn — a candlestick chart needs rows named Open, High, Low and Close.",
    update:
      "Nothing to update — a candlestick chart needs rows named Open, High, Low and Close. The chart on the slide is unchanged.",
    explode: "Nothing to explode — a candlestick chart needs rows named Open, High, Low and Close.",
    batch: [
      "Nothing was drawn for 1 chart — a candlestick chart needs rows named Open, High, Low and Close.",
      "Nothing was drawn for {n} charts — a candlestick chart needs rows named Open, High, Low and Close.",
    ],
    clause: [
      "1 is a candlestick chart without rows named Open, High, Low and Close",
      "{n} are candlestick charts without rows named Open, High, Low and Close",
    ],
  },
  "needs-task-rows": {
    drawn: "Nothing was drawn — a Gantt chart needs rows named Start and End, or Milestone.",
    update:
      "Nothing to update — a Gantt chart needs rows named Start and End, or Milestone. The chart on the slide is unchanged.",
    explode: "Nothing to explode — a Gantt chart needs rows named Start and End, or Milestone.",
    batch: [
      "Nothing was drawn for 1 chart — a Gantt chart needs rows named Start and End, or Milestone.",
      "Nothing was drawn for {n} charts — a Gantt chart needs rows named Start and End, or Milestone.",
    ],
    clause: [
      "1 is a Gantt chart without rows named Start and End, or Milestone",
      "{n} are Gantt charts without rows named Start and End, or Milestone",
    ],
  },
  "needs-tile-codes": {
    drawn: "Nothing was drawn — too few of the categories are codes of one map, such as DK, DE and FR.",
    update:
      "Nothing to update — too few of the categories are codes of one map, such as DK, DE and FR. The chart on the slide is unchanged.",
    explode: "Nothing to explode — too few of the categories are codes of one map, such as DK, DE and FR.",
    batch: [
      "Nothing was drawn for 1 chart — too few of the categories are codes of one map, such as DK, DE and FR.",
      "Nothing was drawn for {n} charts — too few of the categories are codes of one map, such as DK, DE and FR.",
    ],
    clause: ["1 is a tile map with too few codes of one map", "{n} are tile maps with too few codes of one map"],
  },
};

/**
 * The sentence for a chart that draws no mark (`drawsNothing`: only its title, axes and the like), or null for one that
 * does. The headless renderer refuses such a chart on the same test, so the pane and the skill say it of the same charts.
 */
export const noMarksSentence = (
  what: "drawn" | "update" | "explode",
  scene: Scene,
  cfg: ChartConfig,
): StringKey | null => (drawsNothing(scene, cfg) ? SAID[whyNothing(cfg)][what] : null);

/** The same of a batch: how many charts there were nothing to draw of, by reason. Several reasons are one sentence with the count of each. */
export function nothingDrawnSentence(counts: ReadonlyMap<WhyNothing, number>): string {
  const why = (Object.keys(SAID) as WhyNothing[]).flatMap((w) => {
    const n = counts.get(w);
    return n ? [[w, n] as const] : [];
  });
  if (!why.length) return "";
  if (why.length === 1) {
    const [[reason, n]] = why;
    return tn(n, ...SAID[reason].batch, { n });
  }
  const clauses = why.map(([reason, n]) => tn(n, ...SAID[reason].clause, { n }));
  return t("Nothing was drawn for {n} charts — {first} and {second}.", {
    n: why.reduce((sum, [, n]) => sum + n, 0),
    first: clauses.slice(0, -1).join(", "),
    second: clauses[clauses.length - 1],
  });
}

/** The notes of an Insert or an Update that found nothing to draw in the PANE's chart: false as soon as the pane draws marks. */
export const NO_MARKS_NOTES_OF_THE_PANE: StringKey[] = Object.values(SAID).flatMap((s) => [s.drawn, s.update]);
