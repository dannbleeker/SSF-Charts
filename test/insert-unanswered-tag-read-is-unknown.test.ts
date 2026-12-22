/**
 * An Insert whose chart could not be named is "untagged" only when every new shape's tag was READ as
 * absent. A tag the host never answered, or new shapes past the read cap, leave the chart's own shape
 * unexamined: that is "unknown" (the pane says it could not confirm), never "cannot re-open".
 */
import { describe, expect, it, vi } from "vitest";

// The stand-in listings carry the slide's count as a real one does (`slideShapeIds` queues it in its own sync): these sets are WHOLE.
const wholeSet = async (s: Set<string>) => {
  (await import("../src/render/listing-whole")).noteListingWhole(s, s.size);
  return s;
};

type Mode = "present" | "absent" | "unanswered";

async function verdict(modes: Mode[]): Promise<string | undefined> {
  vi.resetModules();
  const ids = modes.map((_, i) => `new${i}`);
  const shapeFor = (id: string) => {
    const m = modes[ids.indexOf(id)];
    const tag = {
      load() {},
      get isNullObject(): boolean {
        if (m === "unanswered") throw new Error("not loaded");
        return m === "absent";
      },
    };
    return { tags: { getItemOrNullObject: () => tag } };
  };
  const slide = { shapes: { getItemOrNullObject: shapeFor } };
  vi.doMock("../src/render/host-run", () => ({
    ppRun: async (cb: (c: unknown) => unknown) =>
      cb({ presentation: { slides: { getItemOrNullObject: () => slide } } }),
  }));
  vi.doMock("../src/render/draw-debris", () => ({ slideShapeIds: async () => wholeSet(new Set(ids)) }));
  vi.doMock("../src/render/host-deadline", () => ({ boundedSync: async () => {} }));
  const unnamed = await import("../src/render/unnamed-insert");
  const state = await import("../src/render/run-state");
  await unnamed.explainUnnamedInsert({
    target: undefined,
    slideId: "s1",
    tagged: false,
    opts: { tagData: "{}" } as never,
    before: await wholeSet(new Set()),
    drawn: ids.length,
  });
  return state.takeUnnamedUntaggedInsert();
}

describe("an unnamed insert's tag read", () => {
  it("a present tag is tagged, even beside an unanswered one", async () => {
    expect(await verdict(["unanswered", "present"])).toBe("tagged");
  });
  it("every tag read as absent is untagged", async () => {
    expect(await verdict(["absent", "absent"])).toBe("untagged");
  });
  it("a tag the host never answered, with none present, is unknown", async () => {
    expect(await verdict(["absent", "unanswered"])).toBe("unknown");
    expect(await verdict(["unanswered"])).toBe("unknown");
  });
  it("a truncated new-shape list with no tag found is unknown", async () => {
    expect(await verdict(Array<Mode>(501).fill("absent"))).toBe("unknown");
  });
});
