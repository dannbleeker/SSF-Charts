import { expect, it } from "vitest";
import { buildKpiTile } from "../src/core/elements";
import type { TextNode } from "../src/core/scene";

const tile = (delta: string) => {
  const { nodes } = buildKpiTile({ label: "Omsætning", value: "12,4 mio.", delta });
  const text = nodes.find((n): n is TextNode => n.kind === "text" && n.name === "kpi-delta")!;
  return { arrow: nodes.find((n) => n.kind === "arrowhead"), text };
};

/** A minus typed as a dash read as no change: no arrow, and grey. */
it("a dash before a number is a minus", () => {
  const minus = tile("-3,1 %");
  for (const delta of [
    "–3,1 %",
    "—3,1 %",
    "–  3,1 %",
    "–€3m",
    "-DKK 3m",
    "€-3",
    "－3",
    "(3,1 %)",
    "(3%) vs LY",
    "(-3)",
    "(DKK 3m)",
    "-US$ 2.1m vs LY",
    "-R$ 3",
    "-Kč 3",
    "-DKK3m",
    "-kr3",
    "DKK -3m",
    "\u20113",
    "Zł -3",
    "-3% vs 2020",
    "kr. -3",
    "$ -3",
    "↓ 3 %",
    "▾ 3 %",
    "3- %",
    "3-%",
    "3- DKK",
    "3 %-",
  ]) {
    expect(tile(delta).arrow, delta).toEqual(minus.arrow);
    expect(tile(delta).text.color, delta).toBe(minus.text.color);
  }
  for (const delta of ["↑ 3 %", "▴ 3 %", "＋3", "$+3", "DKK +3m", "kr. +3", "+12% vs LY", "+0:45 h"])
    expect(tile(delta).arrow, delta).toEqual(tile("+3").arrow);
  for (const delta of [
    "-",
    "- n/a",
    "–",
    "— vs 2024",
    "+0,0 %",
    "+0",
    "+0% vs 2025",
    "▲ 0,0 % vs Q2",
    "(0) vs 2025",
    "+ TBD",
    "+n/a",
    "— Q3 vs Q2",
    "—FY24",
    "12% vs LY",
    "(new)",
    "2019 - YTD",
    "24-DEC",
    "12 - LTM",
  ])
    expect(tile(delta).arrow, delta).toBeUndefined();
});

/** The number shrank to fit its tile and the change below it was cut. */
it("a long change is set smaller before it is cut", () => {
  expect(tile("+12,5 % ift. sidste år").text.text).toBe("+12,5 % ift. sidste år");
  expect(tile("+3 %").text.fontSize).toBe(10);
  expect(tile("+12,5 % ift. samme periode sidste år").text).toMatchObject({ fontSize: 8 });
});
