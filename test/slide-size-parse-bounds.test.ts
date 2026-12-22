// @vitest-environment jsdom
/**
 * The slide size read out of a deck's `presentation.xml` is held to what PowerPoint allows.
 *
 * `parseSlideSizeEmu` took any positive number (`cx="9999999999999"` is 787,401,574 pt, which
 * every placement afterwards took as the slide) and matched `\bcx=`, which `x-cx="1"` satisfies
 * (a hyphen is a word boundary). The file is deck content. `ST_SlideSizeCoordinate` (ECMA-376,
 * the type of `<p:sldSz cx cy>`) allows 914400..51206400 EMU, 1 to 56 inches; a size outside it
 * is no answer, so the caller falls to the next rung or keeps the last good size.
 */
import JSZip from "jszip";
import { describe, expect, it } from "vitest";
import { MAX_SLIDE_EMU, MIN_SLIDE_EMU, parseSlideSizeEmu } from "../src/render/ooxml";
import { slideSizeFromPptxBase64 } from "../src/render/slide-size";

const sized = (attrs: string) => `<p:presentation><p:sldSz ${attrs}/></p:presentation>`;

describe("a slide size outside PowerPoint's own range is no size", () => {
  it("states the range PowerPoint documents: 1 in to 56 in", () => {
    expect(MIN_SLIDE_EMU).toBe(914400);
    expect(MAX_SLIDE_EMU).toBe(51206400);
  });

  it("rejects an absurd size, whichever dimension it is", () => {
    expect(parseSlideSizeEmu(sized('cx="9999999999999" cy="9999999999999"'))).toBeNull();
    expect(parseSlideSizeEmu(sized('cx="9144000" cy="9999999999999"'))).toBeNull();
    expect(parseSlideSizeEmu(sized('cx="9999999999999" cy="6858000"'))).toBeNull();
  });

  it("rejects a size under an inch", () => {
    expect(parseSlideSizeEmu(sized('cx="1" cy="1"'))).toBeNull();
    expect(parseSlideSizeEmu(sized('cx="914399" cy="6858000"'))).toBeNull();
  });

  it("takes both ends of the range, and nothing past them", () => {
    expect(parseSlideSizeEmu(sized('cx="914400" cy="914400"'))).toEqual({ cx: 914400, cy: 914400 });
    expect(parseSlideSizeEmu(sized('cx="51206400" cy="51206400"'))).toEqual({ cx: 51206400, cy: 51206400 });
    expect(parseSlideSizeEmu(sized('cx="51206401" cy="6858000"'))).toBeNull();
  });

  it("still reads the sizes real decks have", () => {
    expect(parseSlideSizeEmu(sized('cx="12192000" cy="6858000"'))).toEqual({ cx: 12192000, cy: 6858000 });
    expect(parseSlideSizeEmu(sized('cy="5143500" cx="9144000" type="screen16x9"'))).toEqual({
      cx: 9144000,
      cy: 5143500,
    });
  });
});

describe("cx and cy are the attributes of those names, not any name that ends in them", () => {
  it("a hyphenated attribute ahead of cx does not shadow it", () => {
    expect(parseSlideSizeEmu(sized('x-cx="1" cx="9144000" cy="6858000"'))).toEqual({ cx: 9144000, cy: 6858000 });
    expect(parseSlideSizeEmu(sized('data-cy="1" cx="9144000" cy="6858000"'))).toEqual({ cx: 9144000, cy: 6858000 });
  });

  it("a size given only under such a name is no size", () => {
    expect(parseSlideSizeEmu(sized('x-cx="9144000" cy="6858000"'))).toBeNull();
    expect(parseSlideSizeEmu(sized('cx="9144000" x-cy="6858000"'))).toBeNull();
  });
});

describe("a deck's exported slide is read through the same rule", () => {
  async function sizeOf(xml: string) {
    const zip = new JSZip();
    zip.file("ppt/presentation.xml", xml);
    return slideSizeFromPptxBase64(await zip.generateAsync({ type: "base64", compression: "DEFLATE" }));
  }

  it("an absurd size is no answer, so the ladder moves on", async () => {
    expect(await sizeOf(sized('cx="9999999999999" cy="9999999999999"'))).toBeNull();
  });

  it("the hyphenated attribute does not decide the width", async () => {
    const got = await sizeOf(sized('x-cx="1" cx="9144000" cy="6858000"'));
    expect(got?.width).toBe(720);
  });
});
