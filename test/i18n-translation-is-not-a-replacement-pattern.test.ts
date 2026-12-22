// @vitest-environment jsdom
import { describe, expect, it } from "vitest";
import { EN, localizePane, registerLanguage, t, type StringKey } from "../src/taskpane/i18n";
import { canonicalSlideSize } from "../src/render/ooxml";

// String.replace reads "$$", "$&", "$1" in its REPLACEMENT string. A translation is text, not a pattern.
describe("a translation holding replacement-pattern characters", () => {
  it("reaches the button unchanged", () => {
    const dict = Object.fromEntries((Object.keys(EN) as StringKey[]).map((k) => [k, k])) as Record<StringKey, string>;
    dict["Import"] = "Import US$$ & $& $1 $` $'-ready";
    registerLanguage("xx", dict);
    document.body.innerHTML = "<button id='b'>  Import </button>";
    localizePane("xx");
    expect(t("Import")).toBe("Import US$$ & $& $1 $` $'-ready");
    expect(document.getElementById("b")!.textContent).toBe("  Import US$$ & $& $1 $` $'-ready ");
  });

  it("the slide-size rewrite still writes its numbers", () => {
    const out = canonicalSlideSize('<p:presentation><p:sldSz cx="1" cy="2"/></p:presentation>', {
      cx: 9144000,
      cy: 5143500,
    });
    expect(out).toContain('<p:sldSz cx="9144000" cy="5143500"/>');
  });
});
