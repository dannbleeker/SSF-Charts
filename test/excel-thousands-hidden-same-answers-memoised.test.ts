import { describe, expect, it } from "vitest";
import { thousandsHidden } from "../src/excel/cell-text";
import { formatPattern, isDateFormat } from "../src/excel/serial-dates";

// `thousandsHidden` takes a format code apart once per code. Its answers are what the per-cell version gave: this holds that
// version as the reference.
function sectionFor(value: number, sections: string[]): string {
  const conditions = sections.map((s) => /\[(<=|>=|<>|<|>|=)\s*(-?\d+(?:\.\d+)?)\]/.exec(s));
  if (conditions.some(Boolean)) {
    const holds = (op: string, than: number) =>
      op === "<"
        ? value < than
        : op === ">"
          ? value > than
          : op === "<="
            ? value <= than
            : op === ">="
              ? value >= than
              : op === "="
                ? value === than
                : value !== than;
    const at = conditions.findIndex((c) => !c || holds(c[1], Number(c[2])));
    return sections[at] ?? "";
  }
  return (value < 0 && sections[1]) || sections[0];
}
function reference(value: unknown, code: unknown): number {
  if (typeof value !== "number" || !Number.isFinite(value) || value === 0) return 0;
  if (typeof code !== "string" || !formatPattern(code).includes(",") || isDateFormat(code)) return 0;
  const sections = code.replace(/"[^"]*"|[\\_*][^]/g, "").split(";");
  const section = sectionFor(value, sections).replace(/\[[^\]]*\]/g, "");
  return section.split(".").reduce((n, part) => n + (/[0#?](,+)[^0#?,]*$/.exec(part)?.[1].length ?? 0), 0);
}

describe("thousandsHidden, taken apart once per format code", () => {
  const codes = [
    "#,##0",
    "#,##0,",
    "#,##0,,",
    '#,##0,"K"',
    '[>=1000]#,##0,"K";0',
    "0,;-0,",
    "0,;",
    "#,##0.0,;(#,##0.0,)",
    '[<1000]0;[<1000000]#,##0,"K";#,##0,,"M"',
    "[>5]0,;[<-5]0,,",
    "yyyy-mm-dd",
    "General",
    "",
    null,
    42,
  ];
  const values = [0, 1, -1, 500, 1234, -1234567, 2500000, 7.5, NaN, Infinity, "x", null];
  it("answers every code and value as the per-cell reading did, repeatedly", () => {
    for (let pass = 0; pass < 2; pass++)
      for (const code of codes)
        for (const v of values) expect(thousandsHidden(v, code), `${code} ${v}`).toBe(reference(v, code));
  });
});
