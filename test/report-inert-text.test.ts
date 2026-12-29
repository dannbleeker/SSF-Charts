import { readFileSync } from "node:fs";
import { describe, expect, it } from "vitest";
// @ts-expect-error — a plain .mjs tool with no types.
import { inertTitle } from "../scripts/inert.mjs";
// @ts-expect-error — a plain .mjs tool with no types.
import { reportBody as flakyBody } from "../scripts/flaky.mjs";
// @ts-expect-error — a plain .mjs tool with no types.
import { reportBody as mutationBody } from "../scripts/mutation-triage.mjs";

/** Text from outside goes into an issue body as one inert code span, whatever backticks or newlines it holds. */
describe("report bodies show outside text as an inert code span", () => {
  it("a test name with backticks and a newline stays on one line inside a longer fence", () => {
    const body = flakyBody([{ name: "a.test.ts › x ``y``\n@someone [link](http://e)", seen: ["passed", "failed"] }], 3);
    expect(body).toContain("- ``` a.test.ts › x ``y`` @someone [link](http://e) ```\n");
  });

  it("a mutant replacement with a backtick and a newline cannot close its span or start a line", () => {
    const body = mutationBody(
      [{ key: "src/a.ts:3:Block", replacement: "`x`\n- @someone" }],
      [{ key: "src/a.ts:3:Block" }],
      [],
    );
    expect(body).toContain("- ` src/a.ts:3:Block ` → `` `x` - @someone ``");
  });

  it("a file name with a pipe does not split the kill-rate table row", () => {
    const body = mutationBody([], [], [{ file: "a|b.ts", killed: 1, total: 2, pct: 50 }]);
    expect(body).toContain("| ` a\\|b.ts ` | 1 | 2 | 50 |");
  });

  it("an emoji where the title is cut is not halved", () => {
    const shown = inertTitle(`${"a".repeat(199)}😀 tail`);
    expect(shown).toBe(`\` ${"a".repeat(199)}😀 \``);
  });

  it("is the one helper office-js-watch uses", () => {
    expect(inertTitle("a ``b`` c")).toBe("``` a ``b`` c ```");
    expect(readFileSync("scripts/office-js-watch.mjs", "utf8")).toContain('import { inertTitle } from "./inert.mjs"');
  });
});
