/**
 * "None of the new shapes carries the config" is concluded only from a listing that ANSWERED and is PROVEN whole. An after-listing
 * whose shape count never answered proves nothing (a shape it left out may be the chart itself), and used to be let through to
 * "untagged" (the pane: the chart cannot be reopened). It is "unknown"; a whole listing still says "untagged", and so does the true
 * refusal it is judged against.
 */
import { afterEach, describe, expect, it, vi } from "vitest";

afterEach(() => {
  vi.resetModules();
  for (const m of ["host-run", "draw-debris", "host-deadline"]) vi.doUnmock("../src/render/" + m);
});

type Count = "whole" | "never-answered" | "not-asked" | "short";

async function verdictOf(count: Count): Promise<string | undefined> {
  vi.resetModules();
  const tag = { load() {}, isNullObject: true };
  const slide = { shapes: { getItemOrNullObject: () => ({ tags: { getItemOrNullObject: () => tag } }) } };
  vi.doMock("../src/render/host-run", () => ({
    ppRun: async (cb: (c: unknown) => unknown) =>
      cb({ presentation: { slides: { getItemOrNullObject: () => slide } } }),
  }));
  const { noteListingWhole } = await import("../src/render/listing-whole");
  const listed = (total: number | undefined | "skip") => {
    const s = new Set(["old", "n0", "n1"]);
    if (total !== "skip") noteListingWhole(s, total);
    return s;
  };
  const now = {
    whole: () => listed(3),
    "never-answered": () => listed(undefined),
    "not-asked": () => listed("skip"),
    short: () => listed(7),
  }[count];
  vi.doMock("../src/render/draw-debris", () => ({ slideShapeIds: async () => now() }));
  vi.doMock("../src/render/host-deadline", () => ({ boundedSync: async () => {} }));
  const unnamed = await import("../src/render/unnamed-insert");
  const state = await import("../src/render/run-state");
  const before = new Set(["old"]);
  noteListingWhole(before, 1);
  await unnamed.explainUnnamedInsert({
    target: undefined,
    slideId: "s1",
    tagged: false,
    opts: { tagData: "{}" } as never,
    before,
    drawn: 2,
  });
  return state.takeUnnamedUntaggedInsert();
}

describe("the after-listing of an unnamed insert", () => {
  it("whose count never answered is unknown", async () => {
    expect(await verdictOf("never-answered")).toBe("unknown");
  });
  it("that no count was asked of is unknown", async () => {
    expect(await verdictOf("not-asked")).toBe("unknown");
  });
  it("that the count contradicts is unknown", async () => {
    expect(await verdictOf("short")).toBe("unknown");
  });
  it("CONTROL: a listing proven whole, every new shape untagged, is untagged: the true refusal", async () => {
    expect(await verdictOf("whole")).toBe("untagged");
  });
});
