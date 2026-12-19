import { afterEach, describe, expect, it, vi } from "vitest";
import { insertSceneIntoSlide } from "../src/render/powerpoint";
import { toHex6 } from "../src/core/color";
import { installHost, makeSlide } from "./helpers/office-host";

afterEach(() => vi.unstubAllGlobals());

/**
 * `officeHex` handed a CSS colour NAME to Office.js verbatim, in whatever case it
 * was written ("RED", "grey", "rebeccapurple"). Every colour that reaches the host
 * is a `#RRGGBB`, from the repo's own table in color.ts, so the live sink draws
 * what the SVG preview and the skill's pptx draw.
 */
const fillOf = async (color: string) => {
  const slide = makeSlide("s1");
  installHost([slide]);
  await insertSceneIntoSlide({
    width: 100,
    height: 60,
    nodes: [{ kind: "rect", x: 0, y: 0, w: 40, h: 20, fill: color, name: "seg-0-0" }],
  });
  return slide.created.map((s) => s.fillColor).filter(Boolean) as string[];
};

describe("a CSS colour name reaches the host as #RRGGBB", () => {
  it.each([
    ["RED", "#ff0000"],
    ["red", "#ff0000"],
    ["grey", "#808080"],
    ["gray", "#808080"],
    ["rebeccapurple", "#663399"],
    ["steelblue", "#4682b4"],
  ])("%s", async (name, hex) => {
    expect(toHex6(name)).toBe(hex);
    expect(await fillOf(name)).toEqual([hex]);
  });

  it("an unknown word still falls back to the same grey as before", async () => {
    expect(await fillOf("banana")).toEqual([toHex6("banana")]);
  });
});
