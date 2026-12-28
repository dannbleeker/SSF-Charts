import { expect, it } from "vitest";
// @ts-expect-error — plain .mjs tool, no types.
import { soundRound } from "../scripts/round-file.mjs";
// @ts-expect-error — plain .mjs tool, no types.
import { survey } from "../scripts/slide-provenance.mjs";
// @ts-expect-error — plain .mjs tool, no types.
import { loadRounds } from "../scripts/rounds-gate.mjs";
// @ts-expect-error — plain .mjs tool, no types.
import { fatalScenarios, scenarioRatesOver, scenarioRuns } from "../scripts/triage.mjs";
// @ts-expect-error — plain .mjs tool, no types.
import { poolTagRoutes } from "../scripts/round-pools.mjs";
// @ts-expect-error — plain .mjs tool, no types.
import { slideSizeFrom, verdictsFrom } from "../scripts/salvage-crashed.mjs";

const odd = [
  null,
  5,
  "x",
  [],
  { deck: 5, trace: 5 },
  { deck: { inventory: 5, newSlides: 5 }, trace: { entries: 5 }, findings: "x", steps: 5 },
  { deck: { inventory: [null, 1] }, trace: { entries: [null, 5, "x", []] }, findings: [null], steps: [null] },
];

it("the archive's readers skip what is no round and what is odd in one", () => {
  const names = odd.map((_, i) => `${100 + i}-x.json`);
  const read = (p: string) => JSON.stringify(odd[Number(/(\d+)-x/.exec(p)![1]) - 100]);
  expect(() => survey("r", () => names, read)).not.toThrow();
  const rounds = loadRounds("r", () => names, read);
  expect(rounds).toHaveLength(3);
  expect(rounds.unreadable).toHaveLength(4);
  expect(rounds[2].trace.entries).toEqual([]);
});

it("a crash record's odd findings and steps are none", () => {
  for (const c of odd.map((v) => soundRound(v))) {
    expect(verdictsFrom(c)).toEqual([]);
    expect(() => slideSizeFrom(c)).not.toThrow();
  }
});

it("a sound round comes back as it was", () => {
  const round = {
    deck: { inventory: [{ slideId: "a" }], newSlides: ["a"] },
    trace: { entries: [{ ms: 1 }] },
    steps: ["1.2s  a step"],
    build: "b",
  };
  expect(soundRound(round)).toEqual(round);
});

it.each(["constructor", "__proto__", "toString"])("a scenario or route called %s is counted like any other", (name) => {
  const crash = {
    steps: [{ m: `scenario starting name=${name} deckSlides=1` }, `scenario starting name=${name} deckSlides=1`],
  };
  const { deaths, credits } = fatalScenarios([crash]);
  expect([deaths[name], credits[name].length]).toEqual([1, 1]);
  expect(scenarioRuns([{ selftest: [{ name, ok: true }] }], [])[name]).toBe(1);
  expect(scenarioRatesOver([{ selftest: [{ name, ok: false }] }]).per[name]).toEqual({ ran: 1, failed: 1 });
  const entry = { message: "tagging failed", data: { from: name, charts: 2 } };
  expect(poolTagRoutes([{ trace: { entries: [entry] } }]).routes).toEqual([{ route: name, ok: 0, failed: 2 }]);
  expect(({} as { ran?: number }).ran).toBeUndefined();
});
