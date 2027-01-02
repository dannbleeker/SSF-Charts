import { expect, it } from "vitest";
import {
  annularSectorPoints,
  arrowheadBox,
  buildChart,
  CHART_KINDS,
  dashKind,
  sampleConfig,
  symbolPreset,
  segmentShape,
} from "../src/index";
import { makeAddNode } from "../skill/scripts/pptx-paint.mjs";

/**
 * pptxgenjs names a shape that has no name by counting the slide's shapes, so a chart of 25,000 took half a minute on that alone,
 * and the shape got a name ("Shape 7") that says nothing.
 */
it("hands the deck writer the engine's name for every shape", () => {
  const names: unknown[] = [];
  const slide = {
    addShape: (_: string, o: { objectName?: string }) => names.push(o.objectName),
    addText: (_: string, o: { objectName?: string }) => names.push(o.objectName),
  };
  const add = makeAddNode({ dashKind, annularSectorPoints, symbolPreset, arrowheadBox, segmentShape });
  for (const { kind } of CHART_KINDS) {
    const { nodes } = buildChart(sampleConfig(kind));
    names.length = 0;
    for (const n of nodes) add(slide, n, 0, 0);
    expect(names.length, kind).toBeGreaterThan(0);
    expect(names, kind).toEqual(nodes.map((n) => n.name ?? "part"));
  }
});
