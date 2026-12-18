// @vitest-environment jsdom
/**
 * pptxgenjs reads any number of 100 or more as EMU already and writes it
 * unrounded, which is not a valid coordinate (`<a:off x="101.94...">`, which
 * PowerPoint repairs). `pptx-paint.mjs` clamped only a text box's w and h; every
 * other position and size reached the library as inches however large.
 */
import { describe, expect, it } from "vitest";
import JSZip from "jszip";
import { buildDeckBase64 } from "../src/render/pptx-deck";
import { buildChart } from "../src/core/chart";
import { sampleConfig } from "../src/core/samples";

async function fractionalEmu(nodes: object[], width?: number) {
  const scene = buildChart(width ? { ...sampleConfig("clustered"), width, height: 300 } : sampleConfig("clustered"));
  scene.nodes = [...scene.nodes, ...(nodes as never[])];
  const built = await buildDeckBase64([{ scene, title: "Chart" }]);
  const zip = await JSZip.loadAsync(built.base64, { base64: true });
  const xml = await zip.file("ppt/slides/slide1.xml")!.async("string");
  return [...xml.matchAll(/<a:(?:ext|off|chOff|chExt) [^>]*>/g)].map((m) => m[0]).filter((t) => /="-?\d+\.\d/.test(t));
}

const text = (o: object) => ({
  kind: "text",
  x: 10,
  y: 10,
  w: 50,
  h: 20,
  text: "x",
  fontSize: 10,
  color: "#000",
  align: "left",
  valign: "middle",
  name: "t",
  ...o,
});

describe("positions and sizes past 100 inches", () => {
  it("text box x beyond 7200pt", async () => {
    expect(await fractionalEmu([text({ x: 7300 })])).toEqual([]);
  });
  it("text box y beyond 7200pt", async () => {
    expect(await fractionalEmu([text({ y: 7300 })])).toEqual([]);
  });
  it("rect wider than 7200pt", async () => {
    expect(await fractionalEmu([{ kind: "rect", x: 10, y: 10, w: 7300, h: 20, fill: "#ccc", name: "r" }])).toEqual([]);
  });
  it("line to 7300", async () => {
    const line = { kind: "line", x1: 0, y1: 0, x2: 7300, y2: 5, stroke: "#000", strokeWidth: 1, name: "l" };
    expect(await fractionalEmu([line])).toEqual([]);
  });
  it("ellipse of radius 4000", async () => {
    const e = { kind: "ellipse", cx: 100, cy: 100, rx: 4000, ry: 4000, fill: "#ccc", name: "e" };
    expect(await fractionalEmu([e])).toEqual([]);
  });
  it("chevron past 7200pt", async () => {
    expect(await fractionalEmu([{ kind: "chevron", x: 7300, y: 10, w: 50, h: 20, fill: "#ccc", name: "c" }])).toEqual(
      [],
    );
  });
});

describe("what stays as it was", () => {
  it("an ordinary chart paints whole EMU", async () => {
    expect(await fractionalEmu([])).toEqual([]);
  });
  it("a 7199pt-wide chart paints whole EMU", async () => {
    expect(await fractionalEmu([], 7199)).toEqual([]);
  });
  it("a text box inside the limit keeps its place", async () => {
    expect(await fractionalEmu([text({ x: 3000, w: 90 })])).toEqual([]);
  });
});
