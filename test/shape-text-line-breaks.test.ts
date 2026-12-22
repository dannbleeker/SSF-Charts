import { afterEach, describe, expect, it, vi } from "vitest";
import { insertSceneIntoSlide } from "../src/render/powerpoint";
import { labelLines } from "../src/core/scene";
import { installHost, makeSlide } from "./helpers/office-host";

afterEach(() => vi.unstubAllGlobals());

const chr = (code: number) => String.fromCharCode(code);
/** Every spelling of a line break a label can carry: CR LF, VT, FF, NEL, LS, PS, and a mix. */
const SPELLINGS: [string, string][] = [
  ["CR LF", `one${chr(13)}${chr(10)}two`],
  ["VT", `one${chr(11)}two`],
  ["FF", `one${chr(12)}two`],
  ["NEL", `one${chr(0x85)}two`],
  ["LS", `one${chr(0x2028)}two`],
  ["PS", `one${chr(0x2029)}two`],
  ["mixed", `one${chr(10)}two${chr(13)}${chr(10)}three${chr(0x2028)}four`],
];
const NOT_A_PLAIN_LF = new RegExp(`[${chr(13)}${chr(11)}${chr(12)}${chr(0x85)}${chr(0x2028)}${chr(0x2029)}]`);

/**
 * The SVG and pptx sinks normalise every spelling of a line break through
 * `labelLines`, and the layout sized the box for that count. The live adder
 * handed the raw text to PowerPoint, which counts breaks its own way.
 */
describe("a text node's line breaks reach the live host as the lines the layout sized for", () => {
  for (const [name, text] of SPELLINGS)
    it(name, async () => {
      const slide = makeSlide("s1");
      installHost([slide]);
      const scene = {
        width: 200,
        height: 100,
        nodes: [{ kind: "text" as const, x: 0, y: 0, w: 100, h: 60, text, fontSize: 12, fill: "#000000" }],
      };
      await insertSceneIntoSlide(scene as never, {});
      const drawn = slide.created.find((s) => s.type === "text");
      expect(drawn, "a text box was drawn").toBeTruthy();
      expect(drawn!.text).toBe(labelLines(text).join(chr(10)));
      expect(NOT_A_PLAIN_LF.test(drawn!.text ?? "")).toBe(false);
    });
});
