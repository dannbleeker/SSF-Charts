// @vitest-environment jsdom
/** The lists of kinds in skill/reference.md were typed by hand, option by option, and eleven options some kinds ignore had none. */
import { describe, expect, it } from "vitest";
import { readFileSync } from "node:fs";
import { CHART_KINDS } from "../src/core/samples";
import type { PaneControl } from "../src/taskpane/options-panel";
import { installHost, makeSlide } from "./helpers/office-host";
import { bootPane } from "./helpers/pane-boot";

const reference = readFileSync("skill/reference.md", "utf8");

describe("the skill's reference", () => {
  it("reference.md names the kinds that read an option, where some do not", async () => {
    installHost([makeSlide("s1")]);
    await bootPane();
    const { CONTROL_KINDS } = await import("../src/taskpane/options-panel");
    const all = CHART_KINDS.map((k) => k.kind as string);
    const lines = reference.split("\n");
    const wrong = (Object.keys(CONTROL_KINDS) as PaneControl[]).flatMap((control) => {
      const key = control === "axisTitle" ? "valueAxisTitle" : control;
      const at = lines.findIndex((l) => l.trim().startsWith(key + "?:"));
      // The pane's own controls, the number format's fields and what is said for several options at once elsewhere.
      if (
        at < 0 ||
        ["categoryAxis", "seriesLabels", "valueAxis", "gridlines", "horizontal", "grouping", "suffix"].includes(key)
      )
        return [];
      const end = lines.findIndex((l, i) => i > at && /^\s*[a-zA-Z]+\?:/.test(l));
      const said = lines.slice(at, end).join(" ");
      const reads = CONTROL_KINDS[control];
      if (/kinds as `cagr`/.test(said)) return reads === CONTROL_KINDS.cagr ? [] : [key];
      const ignores = all.filter((k) => !reads.includes(k));
      const names = (list: readonly string[]) => list.every((k) => new RegExp(`\\b${k}\\b`).test(said));
      return names(reads) || names(ignores) ? [] : [key];
    });
    expect(wrong).toEqual([]);
  });
});
