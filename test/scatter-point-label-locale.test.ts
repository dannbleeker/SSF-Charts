import { describe, expect, it } from "vitest";
import { build } from "./text-ink-overlap-helpers";

const labels = (kind: "scatter" | "bubble", locale?: string) =>
  build({
    kind,
    decorations: { segmentLabels: true, labelContent: ["value"] },
    numberFormat: locale ? { locale, decimals: 1 } : { decimals: 1 },
    data: {
      categories: ["P", "Q"],
      series: [
        { name: "X", values: [12, 25] },
        { name: "Y", values: [30, 55] },
        ...(kind === "bubble" ? [{ name: "Size", values: [4, 9] }] : []),
      ],
    },
  })
    .filter((n) => n.kind === "text" && /^\(/.test(n.text ?? ""))
    .map((n) => n.text as string);

describe("a point label's (x, y) pair is not ambiguous in a comma-decimal locale", () => {
  for (const kind of ["scatter", "bubble"] as const) {
    it(`${kind}: en-US keeps the comma`, () => {
      expect(labels(kind, "en-US")).toContain("(12.0, 30.0)");
    });
    it(`${kind}: de-DE separates the pair with a semicolon`, () => {
      const l = labels(kind, "de-DE");
      expect(l).toContain("(12,0; 30,0)");
      expect(l.some((t) => /,\d, /.test(t))).toBe(false);
    });
    it(`${kind}: de_DE (underscore) is read the same way`, () => {
      expect(labels(kind, "de_DE")).toContain("(12,0; 30,0)");
    });
  }
});
