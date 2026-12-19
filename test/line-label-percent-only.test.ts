import { describe, expect, it } from "vitest";
import { buildChart } from "../src/core/chart";
import { sampleConfig } from "../src/core/samples";
import type { SceneNode } from "../src/core/scene";
import type { ChartConfig, ChartKind } from "../src/core/types";

/**
 * A line point has no share, so a "Label content" of `%` alone has nothing of its
 * own to print. A combo's line keeps its value then; a plain line deleted every
 * point label instead. They answer it the same way now.
 */
function labelTexts(kind: ChartKind, labelContent: string[] | undefined, horizontal = false): string[] {
  const cfg = {
    ...sampleConfig(kind),
    horizontal: horizontal || undefined,
  } as ChartConfig;
  cfg.decorations = { ...cfg.decorations, segmentLabels: true, labelContent: labelContent as never };
  const scene = buildChart(cfg) as unknown as { nodes: SceneNode[] };
  return scene.nodes
    .filter((n) => n.kind === "text" && /^label-\d+-\d+$/.test(n.name ?? ""))
    .map((n) => (n as { text: string }).text);
}

describe('line: "%" alone keeps the value', () => {
  for (const kind of ["line"] as ChartKind[]) {
    for (const horizontal of [false, true]) {
      it(`${kind} ${horizontal ? "sideways" : "upright"}: percent-only prints what value prints`, () => {
        const want = labelTexts(kind, ["value"], horizontal);
        expect(want.length, "the sample draws point labels").toBeGreaterThan(0);
        expect(labelTexts(kind, ["percent"], horizontal)).toEqual(want);
        expect(labelTexts(kind, ["percent", "percent"], horizontal)).toEqual(want);
      });
    }
  }
  it("a line still prints nothing for an empty content list", () => {
    expect(labelTexts("line", [])).toEqual([]);
  });
  it("a line with a share AND a name keeps the name", () => {
    const withName = labelTexts("line", ["percent", "series"]);
    expect(withName.length).toBeGreaterThan(0);
    expect(withName).toEqual(labelTexts("line", ["series"]));
  });
});
