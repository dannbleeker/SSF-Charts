/**
 * A bare `labelContent: "percent"` means what `["percent"]` means.
 *
 * `pointLabelText` gates its "percent alone shows the value" rule on `Array.isArray`, and
 * `segmentLabel` wrapped the bare string as a list and printed "" (no share is known for a point),
 * so the string deleted every point label where the list kept the value. `normalizeConfig` now
 * turns a string that is one known part into a list of that part. An unknown string is left as
 * written, as before.
 */
import { describe, expect, it } from "vitest";
import { buildChart, normalizeConfig } from "../src/core/chart";
import { sampleConfig } from "../src/core/samples";
import type { ChartConfig, ChartKind } from "../src/core/types";

const labels = (cfg: ChartConfig) =>
  buildChart(cfg)
    .nodes.filter((n) => n.kind === "text" && /^label-/.test(n.name ?? ""))
    .map((n) => (n as { text: string }).text);

function withContent(kind: ChartKind, horizontal: boolean, content: unknown): ChartConfig {
  const base = sampleConfig(kind);
  return {
    ...base,
    horizontal,
    decorations: { ...base.decorations, segmentLabels: true, labelContent: content },
  } as unknown as ChartConfig;
}

describe("a bare labelContent string", () => {
  for (const kind of ["line", "combo"] as const)
    for (const horizontal of [false, true])
      it(`${kind} (horizontal ${horizontal}): "percent" labels like ["percent"]`, () => {
        const list = labels(withContent(kind, horizontal, ["percent"]));
        expect(list.length, "set-up: the sample drew no point labels").toBeGreaterThan(0);
        expect(labels(withContent(kind, horizontal, "percent"))).toEqual(list);
      });

  it.each(["value", "percent", "series", "category"])("%s becomes a list of that part", (part) => {
    expect(normalizeConfig(withContent("line", false, part)).decorations?.labelContent).toEqual([part]);
  });

  it("an unknown string is an option that was not given", () => {
    expect(normalizeConfig(withContent("line", false, "nonsense")).decorations?.labelContent).toBeUndefined();
  });
});
