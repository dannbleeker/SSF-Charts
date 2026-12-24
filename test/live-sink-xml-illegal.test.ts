import { afterEach, describe, expect, it, vi } from "vitest";
import { insertSceneIntoSlide } from "../src/render/powerpoint";
import { applyAltText } from "../src/render/shape-draw";
import { buildChart } from "../src/core/chart";
import { installHost, makeSlide } from "./helpers/office-host";

afterEach(() => vi.unstubAllGlobals());

/**
 * The live Office sink hands PowerPoint text the other two sinks (svg.ts, the
 * skill's pptx-paint.mjs, ooxml.ts) clean through the shared `xmlText` rule: no
 * character XML 1.0 forbids, and no lone surrogate. Office.js writes the string
 * into the part as is, and an illegal character corrupts the slide.
 */
/* eslint-disable no-control-regex -- matching control characters is the point */
const ILLEGAL =
  /[\u0000-\u0008\u000B\u000C\u000E-\u001F\uFFFE\uFFFF]|[\uD800-\uDBFF](?![\uDC00-\uDFFF])|(?<![\uD800-\uDBFF])[\uDC00-\uDFFF]/;
/* eslint-enable no-control-regex */

describe("live Office sink and the characters XML 1.0 forbids", () => {
  it("a chart's title, categories and series names reach the text boxes clean", async () => {
    const slide = makeSlide("s1");
    installHost([slide]);
    const scene = buildChart({
      kind: "clustered",
      width: 480,
      height: 300,
      title: "Rev\u0001enue\ud800",
      data: { categories: ["A\u0008", "B￾"], series: [{ name: "S\u0002", values: [1, 2] }] },
    } as never);
    await insertSceneIntoSlide(scene, { altText: scene.desc, altTitle: scene.title });
    const texts = slide.created.filter((s) => s.type === "text").map((s) => s.text ?? "");
    expect(texts.filter((t) => ILLEGAL.test(t))).toEqual([]);
    expect(texts.some((t) => t.includes("Revenue"))).toBe(true);
  });

  it("keeps a real surrogate pair and a line break", async () => {
    const slide = makeSlide("s1");
    installHost([slide]);
    await insertSceneIntoSlide({
      width: 100,
      height: 60,
      nodes: [{ kind: "text", x: 0, y: 0, w: 80, h: 30, text: "a\u{1F600}\nb", fontSize: 12, color: "#000000" }],
    } as never);
    expect(slide.created.map((s) => s.text)).toContain("a\u{1F600}\nb");
  });

  it("alt text and alt title are stripped too", async () => {
    installHost([makeSlide("s1")]);
    const shape: Record<string, string> = {};
    applyAltText(shape as never, { altText: "desc\u0001\ud800", altTitle: "ti\u0008tle" } as never);
    expect(shape.altTextDescription).toBe("desc");
    expect(shape.altTextTitle).toBe("title");
  });

  it("alt text reads a vertical tab or a line separator as a space", () => {
    installHost([makeSlide("s1")]);
    const shape: Record<string, string> = {};
    applyAltText(shape as never, { altText: "North\u000bregion\u2028East" } as never);
    expect(shape.altTextDescription).toBe("North region East");
  });
});
