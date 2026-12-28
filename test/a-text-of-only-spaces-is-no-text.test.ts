import { expect, it } from "vitest";
import { buildChart } from "../src/core/chart";
import { CHART_KINDS, sampleConfig } from "../src/core/samples";

/** A title of one space took the title's room and drew a text shape nobody can see. */
it.each(CHART_KINDS.map((k) => k.kind))("a %s chart with blank texts is the chart with none", (kind) => {
  const { title: _title, footnote: _footnote, valueAxisTitle: _axis, ...sample } = sampleConfig(kind);
  const decorations = { ...sample.decorations, callouts: undefined, bands: undefined };
  const bare = { ...sample, decorations: { ...decorations, bands: [{ axis: "x" as const, from: 0, to: 1 }] } };
  const none = buildChart(bare);
  for (const blank of [" ", "\t", "\v", "\n \r\n", " "]) {
    const scene = buildChart({
      ...bare,
      title: blank,
      footnote: blank,
      valueAxisTitle: blank,
      decorations: {
        ...decorations,
        callouts: [{ category: 0, text: blank }],
        bands: [{ axis: "x", from: 0, to: 1, label: blank }],
      },
    });
    expect(scene.nodes).toEqual(none.nodes);
  }
});
