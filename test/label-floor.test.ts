import { describe, expect, it } from "vitest";
import { buildChart } from "../src/core/chart";
import { CHART_KINDS, sampleConfig } from "../src/core/samples";
import type { TextNode } from "../src/core/scene";
import type { ChartConfig, ChartKind } from "../src/core/types";
import { MIN_LABEL_FS } from "../src/core/layout/frame";

/**
 * MIN_LABEL_FS (5pt) is the documented floor: a label that would have to go
 * below it is not drawn. Shrink loops that step down in half points used to
 * walk from above the floor to below it and draw there.
 */
const cfgOf = (kind: ChartKind, over: Record<string, unknown> = {}) =>
  ({ ...JSON.parse(JSON.stringify(sampleConfig(kind))), ...over }) as ChartConfig;

function below(kind: ChartKind, w: number, h: number, fs: number, over: Record<string, unknown> = {}): string[] {
  const cfg = cfgOf(kind, { width: w, height: h, style: { fontSize: fs }, ...over });
  return buildChart(cfg)
    .nodes.filter(
      (n): n is TextNode =>
        n.kind === "text" && !!(n as TextNode).text && (n as TextNode).fontSize < MIN_LABEL_FS - 1e-9,
    )
    .map((t) => `${kind} ${w}x${h}@${fs} ${t.name} ${t.fontSize.toFixed(2)}pt "${t.text.slice(0, 12)}"`);
}

describe("nothing is drawn below the 5pt label floor", () => {
  it("the finder's four probes", () => {
    const small = [
      ...below("cascade", 80, 60, 9),
      ...below("stacked", 80, 60, 10, { decorations: { seriesLabels: true } }),
      ...below("mekko", 80, 60, 10, { decorations: { seriesLabels: true } }),
      ...below("sunburst", 300, 60, 10),
    ];
    expect(small).toEqual([]);
  });

  it("a footnote that needs the floor still prints, at the floor", () => {
    const cfg = cfgOf("cascade", { width: 80, height: 60, style: { fontSize: 9 }, footnote: "Source: x" });
    const foot = buildChart(cfg).nodes.find((n) => (n as TextNode).name === "footnote") as TextNode | undefined;
    expect(foot).toBeTruthy();
    expect(foot!.fontSize).toBeGreaterThanOrEqual(MIN_LABEL_FS);
  });

  it("a roomy chart is untouched by the floor", () => {
    const small: string[] = [];
    for (const { kind } of CHART_KINDS) small.push(...below(kind, 480, 300, 10));
    expect(small).toEqual([]);
  });
});
