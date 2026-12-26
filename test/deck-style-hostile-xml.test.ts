import { describe, expect, it } from "vitest";
import { DECK_STYLE_NS, styleFromXml, styleToXml } from "../src/core/deck-style";

const style = { palette: ["#2a78d6", "#1baf7a"], fontFamily: "Segoe UI", fontSize: 11 };

describe("reading a deck's style part from a deck we did not write", () => {
  it("treats an oversized part as unreadable, the way a malformed one is", () => {
    const pad = " ".repeat(70_000);
    const xml = styleToXml(style).replace("</powerchartStyle>", `${pad}</powerchartStyle>`);
    expect(xml.length).toBeGreaterThan(65_536);
    expect(styleFromXml(xml)).toBeNull();
  });

  it("still reads a part of ordinary size, with the host's own whitespace and attribute order", () => {
    const xml = `<?xml version="1.0"?>\n<powerchartStyle  foo="1" xmlns="${DECK_STYLE_NS}" >\n${JSON.stringify(style)}\n</powerchartStyle>`;
    expect(styleFromXml(xml)).toEqual(style);
    expect(styleFromXml(styleToXml(style))).toEqual(style);
  });

  it("skips a look-alike element name and reads the real one", () => {
    const xml = `<powerchartStyleX a="1"></powerchartStyleX>${styleToXml(style)}`;
    expect(styleFromXml(xml)).toEqual(style);
  });

  it("answers many unclosed openings in linear time", () => {
    const xml = `xmlns="${DECK_STYLE_NS}" ` + "<powerchartStyle ".repeat(40_000);
    const t0 = performance.now();
    expect(styleFromXml(xml)).toBeNull();
    expect(performance.now() - t0).toBeLessThan(250);
  });
});

it("writes no character XML may not hold, which JSON leaves as it is", () => {
  const xml = styleToXml({ ...style, fontFamily: "Arial\uffff\ufffe" });
  expect(xml).not.toMatch(/[\ufffe\uffff]/);
  expect(styleFromXml(xml)?.fontFamily).toBe("Arial");
});
