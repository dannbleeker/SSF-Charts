// @vitest-environment jsdom
import { describe, expect, it } from "vitest";
import { errorText, NO_ERROR_DETAIL } from "../src/render/office-error-text";
import { EN, errorLine, registerLanguage, localizePane, type StringKey } from "../src/taskpane/i18n";

describe("errorText for a throw that says nothing", () => {
  it.each([
    ["undefined", undefined],
    ["null", null],
    ["an empty string", ""],
    ["a blank string", "  "],
    ["Error('')", new Error("")],
    ["{}", {}],
    ["{ message: '' }", { message: "" }],
    ["{ message: 5 }", { message: 5 }],
  ])("%s becomes the fixed sentence", (_name, thrown) => {
    expect(errorText(thrown)).toBe(NO_ERROR_DETAIL);
  });

  it("falls back to the code before the sentence", () => {
    expect(errorText({ code: "GeneralException" })).toBe("code=GeneralException");
    expect(errorText(Object.assign(new Error(""), { code: "ItemNotFound" }))).toBe("code=ItemNotFound");
  });

  it("keeps the step beside the sentence", () => {
    expect(errorText({ __powerchartStep: "drawing" })).toBe(`${NO_ERROR_DETAIL} | at=drawing`);
  });

  it("still says what a real error says", () => {
    expect(errorText(new Error("boom"))).toBe("boom");
    expect(errorText("plain text")).toBe("plain text");
    expect(errorText({ toString: () => "custom" })).toBe("custom");
  });

  it("has a catalogue entry, which a language translates", () => {
    expect(Object.keys(EN)).toContain(NO_ERROR_DETAIL);
    const dict = Object.fromEntries((Object.keys(EN) as StringKey[]).map((k) => [k, `DE<${k}>`])) as Record<
      StringKey,
      string
    >;
    registerLanguage("de", dict);
    localizePane("de-DE");
    expect(errorLine(undefined)).toBe(`DE<${NO_ERROR_DETAIL}>`);
    expect(errorLine(new Error("boom"))).toBe("boom");
    localizePane("en-US");
  });
});
