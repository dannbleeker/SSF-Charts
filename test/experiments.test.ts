// @vitest-environment jsdom
import { describe, expect, it, vi } from "vitest";
import { installHost, makeSlide, faults } from "./helpers/office-host";
import { runExperiment, EXPERIMENTS } from "../src/render/experiments";

/**
 * One question, on demand, without a round.
 *
 * A round costs fourteen minutes. `grouped-child-by-id-from-slide` sat in the
 * probe sheet for 125 rounds and was never once answered, and the decision it
 * gates — whether two of every three redraws have a route home — is still open
 * because of it.
 */
describe("running one experiment", () => {
  it("answers the grouped-child question against a host that allows it", async () => {
    installHost([makeSlide("s1")]);
    const r = await runExperiment("grouped-child-by-id");
    // The fake groups and keeps its children addressable, so the mechanism is
    // exercised end to end here even though only a real host can ANSWER it.
    // `refused-by-id` is in the list because the FAKE models this host's 5010 —
    // `InvalidParam passed to GetItem(id)`, errorLocation
    // `ShapeCollection.getItem` — on exactly this lookup. That is a legitimate
    // answer to the question rather than a broken experiment, and the first
    // version of this list left it out and went red.
    expect([
      "yes",
      "reads-but-refuses-writes",
      "refused-by-id",
      "no-such-shape",
      "unreadable",
      "no-child-ids",
      "no-group",
    ]).toContain(r.answer);
    expect(r.asks).toMatch(/inside a group/);
    expect(r.ms).toBeGreaterThanOrEqual(0);
  });

  it("gives the scratch slide back even when the experiment throws", async () => {
    installHost([makeSlide("s1")]);
    const removed: string[] = [];
    const add = vi.fn(async () => "scratch-1");
    const remove = vi.fn(async (id: string) => {
      removed.push(id);
      return true;
    });
    // An experiment that litters is one nobody runs twice, and this one is meant
    // to be run casually while a decision is being made.
    const boom = { id: "boom", asks: "?", run: async () => Promise.reject(new Error("no")) };
    EXPERIMENTS.push(boom);
    try {
      const r = await runExperiment("boom", add, remove);
      expect(r.answer).toBe("threw");
      expect(removed).toEqual(["scratch-1"]);
    } finally {
      EXPERIMENTS.pop();
    }
  });

  it("says so rather than pretending when the host will not give a slide", async () => {
    installHost([makeSlide("s1")]);
    const r = await runExperiment("grouped-child-by-id", async () => null);
    expect(r.answer).toBe("no-scratch-slide");
  });

  it("does not invent an answer for a name nobody registered", async () => {
    installHost([makeSlide("s1")]);
    const r = await runExperiment("not-a-real-experiment");
    expect(r.answer).toBe("no-such-experiment");
  });

  it("reports the host refusing to name the shapes before grouping", async () => {
    installHost([makeSlide("s1")]);
    // The question needs a child id captured BEFORE the group swallows it. A
    // host that will not name a fresh shape cannot be asked at all, and that is
    // a setup failure rather than an answer about groups.
    faults.refuseShapeAdds = true;
    try {
      const r = await runExperiment("grouped-child-by-id");
      expect(["no-child-ids", "threw"]).toContain(r.answer);
    } finally {
      faults.refuseShapeAdds = false;
    }
  });

  it("never leaves the slide behind when the cleanup itself fails", async () => {
    installHost([makeSlide("s1")]);
    // A cleanup that throws must not become the experiment's answer — that
    // would be a lie about the host.
    // A REAL slide, so the experiment itself succeeds and the only failure is
    // the cleanup. Pointing it at a slide that does not exist tests nothing
    // about cleanup — the experiment throws first, which is how the first
    // version of this test passed for the wrong reason.
    const r = await runExperiment(
      "grouped-child-by-id",
      async () => "s1",
      async () => {
        throw new Error("delete refused");
      },
    );
    expect(r.answer).not.toBe("threw");
    expect(r.detail ?? "").not.toMatch(/delete refused/);
  });
});

/**
 * Every experiment, run against the fake.
 *
 * Not to check WHAT the host answers — only a real host can say that — but to
 * check each one runs end to end, classifies into its own vocabulary, and gives
 * its slide back. These paths are host-answer branches, which is exactly the
 * shape of code that ships uncovered and then throws on the one run that
 * matters.
 */
describe("every registered experiment", () => {
  it("runs, answers in its own vocabulary, and cleans up", async () => {
    const { EXPERIMENTS } = await import("../src/render/experiments");
    for (const e of EXPERIMENTS) {
      installHost([makeSlide("s1")]);
      const r = await runExperiment(e.id);
      expect(r.id, `${e.id} lost its id`).toBe(e.id);
      expect(r.asks, `${e.id} lost its question`).toBe(e.asks);
      expect(typeof r.answer, `${e.id} answered nothing`).toBe("string");
      expect(r.answer.length, `${e.id} answered an empty string`).toBeGreaterThan(0);
      expect(r.ms, `${e.id} reported no duration`).toBeGreaterThanOrEqual(0);
    }
  });

  it("says the slide would not come when the host refuses one", async () => {
    const { EXPERIMENTS } = await import("../src/render/experiments");
    for (const e of EXPERIMENTS) {
      installHost([makeSlide("s1")]);
      const r = await runExperiment(e.id, async () => null);
      expect(r.answer, `${e.id} claimed an answer without a slide`).toBe("no-scratch-slide");
    }
  });

  it("survives a host that refuses every shape add", async () => {
    const { EXPERIMENTS } = await import("../src/render/experiments");
    faults.refuseShapeAdds = true;
    try {
      for (const e of EXPERIMENTS) {
        installHost([makeSlide("s1")]);
        const r = await runExperiment(e.id);
        // The point is that it comes back with a WORD rather than an exception.
        // An experiment that throws on a misbehaving host is useless precisely
        // when it is needed.
        expect(typeof r.answer).toBe("string");
      }
    } finally {
      faults.refuseShapeAdds = false;
    }
  });

  it.each(["group-members-aged-proxy", "addgroup-usable-real-slide"])(
    "takes its shapes back off the person's slide when the host refuses the group: %s",
    async (id) => {
      const own = makeSlide("s1");
      installHost([own]);
      faults.refuseGroups = 1;
      await runExperiment(id);
      expect(faults.refuseGroups, "no group was asked for").toBe(0);
      expect(own.created.filter((s) => !s.deleted)).toHaveLength(0);
    },
  );

  it("survives a host that refuses shapes by id", async () => {
    const { EXPERIMENTS } = await import("../src/render/experiments");
    faults.refuseShapeById = true;
    try {
      for (const e of EXPERIMENTS) {
        installHost([makeSlide("s1")]);
        const r = await runExperiment(e.id);
        expect(typeof r.answer).toBe("string");
      }
    } finally {
      faults.refuseShapeById = false;
    }
  });

  it("survives a host whose ids settle underneath it", async () => {
    const { EXPERIMENTS } = await import("../src/render/experiments");
    faults.newSlideIdSettlesAfter = 2;
    try {
      for (const e of EXPERIMENTS) {
        installHost([makeSlide("s1")]);
        const r = await runExperiment(e.id);
        expect(typeof r.answer).toBe("string");
      }
    } finally {
      faults.newSlideIdSettlesAfter = null;
    }
  });
});
