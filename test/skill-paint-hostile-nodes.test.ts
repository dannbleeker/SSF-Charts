import { describe, expect, it } from "vitest";
import JSZip from "jszip";
import PptxGen from "pptxgenjs";
import { annularSectorPoints, arrowheadBox, dashKind, symbolPreset, segmentShape } from "../src/core/geometry";
import { makeAddNode } from "../skill/scripts/pptx-paint.mjs";

/**
 * `makeAddNode` says it does not assume `finiteNodes` ran, so a scene node is
 * untrusted input to it. These are the values that got through: an infinite
 * `strokeWidth` (`w="Infinity"`), a negative wedge `r` or chevron `w` (a negative
 * `cx`/`cy`), an `align` that is not a string (pptxgenjs throws at writeFile,
 * outside every per-chart guard), and text that is not a string (`[object Object]`).
 */
const addNode = makeAddNode({ dashKind, annularSectorPoints, symbolPreset, arrowheadBox, segmentShape });

const rect = { kind: "rect", x: 1, y: 1, w: 10, h: 10, fill: "#ffffff", stroke: "#000000", strokeWidth: 1 };
const text = {
  kind: "text",
  x: 1,
  y: 1,
  w: 50,
  h: 12,
  text: "t",
  fontSize: 12,
  color: "#000000",
  align: "left",
  valign: "top",
};
const wedge = {
  kind: "wedge",
  cx: 20,
  cy: 20,
  r: 15,
  innerR: 5,
  startAngle: 0,
  endAngle: 120,
  fill: "#ffffff",
  stroke: "#000000",
  strokeWidth: 1,
};
const chevron = { kind: "chevron", x: 1, y: 1, w: 30, h: 12, fill: "#ffffff", flatLeft: false };

async function slidesOf(nodes: object[]): Promise<string[]> {
  const pres = new PptxGen();
  pres.defineLayout({ name: "W", width: 13.333, height: 7.5 });
  pres.layout = "W";
  for (const n of nodes) addNode(pres.addSlide(), n, 0.5, 0.5);
  const zip = await JSZip.loadAsync((await pres.write({ outputType: "nodebuffer" })) as Buffer);
  const xml: string[] = [];
  for (let i = 1; i <= nodes.length; i++) xml.push(await zip.files[`ppt/slides/slide${i}.xml`].async("string"));
  return xml;
}

describe("makeAddNode takes a scene node as untrusted input", () => {
  it("writes no infinite, non-numeric or negative extent into the slide", async () => {
    const hostile: [string, object][] = [
      ["rect strokeWidth Infinity", { ...rect, strokeWidth: Infinity }],
      ["rect strokeWidth -Infinity", { ...rect, strokeWidth: -Infinity }],
      ["rect strokeWidth string", { ...rect, strokeWidth: "9" }],
      ["rect x NaN", { ...rect, x: NaN }],
      ["wedge strokeWidth Infinity", { ...wedge, strokeWidth: Infinity }],
      ["wedge r negative", { ...wedge, r: -10 }],
      ["wedge r negative, full turn", { ...wedge, r: -10, innerR: 0, endAngle: 360 }],
      ["chevron w negative", { ...chevron, w: -20 }],
      ["chevron h negative", { ...chevron, h: -5, flatLeft: true }],
      ["ellipse rx NaN", { kind: "ellipse", cx: 5, cy: 5, rx: NaN, ry: 3, fill: "#fff" }],
      ["symbol size negative", { kind: "symbol", shape: "circle", cx: 5, cy: 5, size: -6, fill: "#fff" }],
      ["arrowhead size negative", { kind: "arrowhead", x: 5, y: 5, size: -6, angle: 30, fill: "#000" }],
      ["line x2 Infinity", { kind: "line", x1: 0, y1: 0, x2: Infinity, y2: 10, stroke: "#000", strokeWidth: 1 }],
      [
        "polygon point NaN",
        {
          kind: "polygon",
          points: [
            { x: 0, y: 0 },
            { x: NaN, y: 1 },
            { x: 5, y: 5 },
            { x: 9, y: 0 },
          ],
          fill: "#fff",
        },
      ],
    ];
    const slides = await slidesOf(hostile.map(([, n]) => n));
    const bad = hostile.flatMap(([label], i) => {
      const xml = slides[i];
      const faults = [/Infinity|NaN|undefined|\[object Object\]/, /\b(?:cx|cy|x|y)="-\d/, /<a:ln w="-/].filter((re) =>
        re.test(xml),
      );
      // A negative offset is legal (a shape may start left of the slide); only an extent cannot be.
      const ext = /<a:ext cx="(-?\d+)" cy="(-?\d+)"/.exec(xml);
      if (ext && (Number(ext[1]) < 0 || Number(ext[2]) < 0)) faults.push(/negative extent/);
      return faults.map((f) => `${label}: ${f}`);
    });
    expect(bad).toEqual([]);
  });

  it("does not throw on an align or valign that is not a known string", async () => {
    const odd = [5, {}, [], null, true, "diagonal", "LEFT"];
    const nodes = odd.flatMap((v) => [
      { ...text, align: v },
      { ...text, valign: v },
    ]);
    const slides = await slidesOf(nodes);
    expect(slides).toHaveLength(nodes.length);
    for (const xml of slides) expect(xml).toContain("<a:t>t</a:t>");
  });

  it("writes text only from a string or a number", async () => {
    const slides = await slidesOf([
      { ...text, text: { a: 1 } },
      { ...text, text: ["a", "b"] },
      { ...text, text: null },
      { ...text, text: undefined },
      { ...text, text: 5 },
      { ...text, text: "five" },
    ]);
    for (const xml of slides.slice(0, 4)) expect(xml, "no text run").not.toContain("<a:t>");
    expect(slides[4]).toContain("<a:t>5</a:t>");
    expect(slides[5]).toContain("<a:t>five</a:t>");
  });

  it("an unusable fontFamily falls back to the default face", async () => {
    const [xml] = await slidesOf([{ ...text, fontFamily: { a: 1 } }]);
    expect(xml).toContain('typeface="Segoe UI"');
    expect(xml).not.toContain("[object Object]");
  });
});
