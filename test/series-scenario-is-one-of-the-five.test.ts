import { expect, it } from "vitest";
import { buildChart } from "../src/core/chart";
import { sampleConfig } from "../src/core/samples";
import type { TextNode } from "../src/core/scene";
import type { ChartConfig } from "../src/core/types";

/** A scenario that is none of the five went into the legend as it stood ("Rev (fc)") over bars drawn as any other. */
it("a scenario that is none of the five is ignored, as an unknown pattern is", () => {
  const words = (scenario: unknown) => {
    const cfg = sampleConfig("clustered");
    const series = cfg.data.series.map((s, i) => (i ? s : { ...s, name: "Rev", scenario }));
    const { nodes } = buildChart({ ...cfg, data: { ...cfg.data, series } } as ChartConfig);
    return nodes.filter((n): n is TextNode => n.kind === "text" && n.text.startsWith("Rev")).map((n) => n.text);
  };
  for (const scenario of ["FC", "fc"]) expect(words(scenario)).toEqual(["Rev (FC)"]);
  for (const scenario of ["XX", "FC1", 5, { a: 1 }]) expect(words(scenario)).toEqual(["Rev"]);
});
