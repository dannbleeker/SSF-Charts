import { describe, expect, it } from "vitest";
import { buildChart } from "../src/core/chart";
import { arrowheadBox, annularSectorPoints, dashKind, segmentShape, symbolPreset } from "../src/core/geometry";
import { sampleConfig } from "../src/core/samples";
import { sceneFingerprint } from "../src/core/scene-diff";
import { makeAddNode } from "../skill/scripts/pptx-paint.mjs";

/**
 * A chart from a generated file is updated by the add-in, which writes a sloped segment's colour on its fill: the file's
 * writer has to draw the same kind of shape, or the update leaves the old colour.
 */
describe("a sloped segment", () => {
  const addNode = makeAddNode({ dashKind, annularSectorPoints, symbolPreset, arrowheadBox, segmentShape });

  it("is a filled rectangle in a generated file for every solid one of a line chart", () => {
    const scene = buildChart(sampleConfig("line"));
    const made: string[] = [];
    const slide = { addShape: (type: string) => made.push(type), addText: () => {} };
    const lines = scene.nodes.filter((n) => n.kind === "line");
    const sloped = lines.filter(
      (n) => segmentShape(n.x1, n.y1, n.x2, n.y2, n.strokeWidth, n.dash, true).kind === "bar",
    );
    expect(sloped.length).toBeGreaterThan(0);
    for (const n of sloped) addNode(slide, n, 0, 0);
    expect(made).toEqual(sloped.map(() => "rect"));
  });

  it("marks the fingerprint, so a chart drawn with line shapes is redrawn once", () => {
    const scene = buildChart(sampleConfig("line"));
    const flat = { ...scene, nodes: scene.nodes.filter((n) => n.kind !== "line") };
    const plain = { ...scene, nodes: scene.nodes.map((n) => (n.kind === "line" ? { ...n, dash: [2, 2] } : n)) };
    const old = (s: typeof scene) => {
      let h = 0x811c9dc5;
      for (const c of JSON.stringify([s.width, s.height, s.nodes])) h = Math.imul(h ^ c.charCodeAt(0), 0x01000193);
      return (h >>> 0).toString(36);
    };
    expect(sceneFingerprint(scene)).not.toBe(old(scene));
    // A chart with none keeps the fingerprint it had: it is updated in place as before.
    expect(sceneFingerprint(flat)).toBe(old(flat));
    expect(sceneFingerprint(plain)).toBe(old(plain));
  });
});
