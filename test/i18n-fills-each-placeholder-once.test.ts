import { describe, expect, it } from "vitest";
import { t } from "../src/taskpane/i18n";

// Placeholders were filled one key after another, so a value holding "{n}" (a chart titled "Q{n}") was filled again by the
// next key. One pass: what a value says is the person's text, not a placeholder.
describe("t() filling placeholders", () => {
  it("does not fill a placeholder that came in through a value", () => {
    const said = t("Same scale: PowerPoint would not redraw {n} charts — {which}.", { which: "Sales {n}", n: 2 });
    expect(said).toBe("Same scale: PowerPoint would not redraw 2 charts — Sales {n}.");
  });
  it("still fills a repeated placeholder, and leaves an unknown one as written", () => {
    expect(t("a {x} b {x} c {y}", { x: 1 })).toBe("a 1 b 1 c {y}");
  });
});
