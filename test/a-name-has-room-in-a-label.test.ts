import { describe, expect, it } from "vitest";
import { capText, MAX_NAME_CHARS, MAX_TEXT_LINES, nameText } from "../src/core/authored-text";
import { buildChart } from "../src/core/chart";
import type { ChartConfig } from "../src/core/types";

/**
 * A name is in every label, and each reader of a label reads all of it: names of 2,000 characters froze the pane, one reader after the
 * other. They are cut where a chart comes in. The short cut made for one reader instead had lost the later lines of a name.
 */
describe("a long name", () => {
  const texts = (cfg: Partial<ChartConfig>) =>
    buildChart({ kind: "stacked", width: 480, height: 300, ...cfg } as ChartConfig).nodes.flatMap((n) =>
      n.kind === "text" ? [n.text] : [],
    );

  it("is cut to a length no line of a slide holds, with a mark", () => {
    const name = "Omsætning ".repeat(100);
    expect(nameText(name)).toHaveLength(MAX_NAME_CHARS);
    expect(nameText(name).endsWith("…")).toBe(true);
    expect(nameText("Omsætning")).toBe("Omsætning");
    // At 6 pt, the smallest text, on a slide 960 pt wide.
    expect(MAX_NAME_CHARS * 6 * 0.54).toBeGreaterThan(960);
  });

  it("of more lines than a slide has room for loses the rest", () => {
    expect(capText("a\n".repeat(500)).split("\n")).toHaveLength(MAX_TEXT_LINES);
    expect(capText("a\n".repeat(5000)).endsWith("a…")).toBe(true);
    const kept = Array.from({ length: MAX_TEXT_LINES }, (_, i) => `line ${i}`).join("\n");
    expect(capText(kept)).toBe(kept);
  });

  it("of two lines is cut line by line in a narrow column", () => {
    const name =
      "Nordamerika og Caribien inklusive alle oversøiske territorier mv.\n" +
      "Canada, Mexico, forhandlere, webshop og datterselskaber i hele regionen";
    const series = ["a", "b"].map((s) => ({ name: s, values: [500, 450, 25] }));
    const label = texts({ kind: "mekko", data: { categories: ["Europe", "Asia", name], series } }).find((s) =>
      s.startsWith("N"),
    )!;
    expect(label.split("\n")).toHaveLength(2);
    for (const line of label.split("\n")) expect(line).toMatch(/…$/);
  });
});
