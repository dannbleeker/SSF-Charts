/**
 * The selection holds more than one chart, and the action works on one.
 *
 * Thrown by `loadChartFromSelection` instead of picking one (owner's decision, 2026-12-24): it used to hand back the first
 * chart whose settings PowerPoint answered for, which need not be the one the person selected first, or meant. The pane
 * says "select one chart" and changes nothing.
 */
import { say } from "./said";

export class SeveralChartsSelected extends Error {
  constructor(readonly charts: number) {
    super(say("{n} charts are selected, and this works on one. Select one chart and try again.", { n: charts }));
    this.name = "SeveralChartsSelected";
  }
}

/** The selection is a group the person made, with a chart inside it, which no selection read reaches. */
export class ChartInUserGroup extends Error {
  constructor() {
    super(say("The selected chart sits inside a group you made — ungroup it first, then select the chart."));
    this.name = "ChartInUserGroup";
  }
}
