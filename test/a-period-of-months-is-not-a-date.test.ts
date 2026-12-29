import { expect, it } from "vitest";
import { buildChart } from "../src/core/chart";
import { parseDateToken } from "../src/core/format";
import type { TextNode } from "../src/core/scene";

/** "Jan-Jun 24" was read as 24 June 2001, so three half years stood within 4 pt of each other and two names were left out. */
it.each([
  "Jan-Jun 24",
  "Jan–Mar 25",
  "Sep-Oct 26",
  "Jan-Mar 2026",
  "Jan–Mar 2026",
  "May-June 2026",
  "Jan - Mar 2026",
  "Nov-Jan 2026",
  "Jan, Feb 2026",
  "Jan Feb Mar 2026",
  "Mon-Fri 2026",
  "Sat Sun 2026",
])("%s is a label", (text) => expect(parseDateToken(text)).toBeNull());

it.each([
  "Jan 2026",
  "Mon 5 Jan 2026",
  "Monday, 5 January 2026",
  "Jan-26",
  "5-Jan-26",
  "2026 Jan 5",
  "Sat, 3 Jan 2026 10:00 am",
])("%s is a date", (text) => expect(parseDateToken(text)).not.toBeNull());

it("a line over half years is spaced evenly and names each", () => {
  const categories = ["Jan-Jun 24", "Jan-Jun 25", "Jan-Jun 26", "Jul-Dec 26"];
  const { nodes } = buildChart({
    kind: "line",
    width: 480,
    height: 300,
    data: { categories, series: [{ name: "S", values: [31, 44, 57, 66] }] },
  });
  const at = categories.map((c) => {
    const n = nodes.find((m): m is TextNode => m.kind === "text" && m.text === c)!;
    return n.x + n.w / 2;
  });
  expect(at[2] - at[1]).toBeCloseTo(at[1] - at[0], 3);
  expect(at[3] - at[2]).toBeCloseTo(at[1] - at[0], 3);
});
