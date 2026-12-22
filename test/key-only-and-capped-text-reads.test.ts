// @vitest-environment jsdom
/**
 * The unnamed-insert check and the free-placeholder read asked a host for more tag or placeholder text than they need, at the real tag cap:
 *  - the unnamed-insert check asked the value of the config tag where it only needs to know it is there;
 *  - the free-placeholder read asked the text of every body placeholder the host called empty, uncapped.
 */
import { afterEach, describe, expect, it, vi } from "vitest";
import { MAX_BODY_TEXT_READS, emptyBodyPlaceholders } from "../src/render/free-placeholders";

// The stand-in listings carry the slide's count as a real one does (`slideShapeIds` queues it in its own sync): these sets are WHOLE.
const wholeSet = async (s: Set<string>) => {
  (await import("../src/render/listing-whole")).noteListingWhole(s, s.size);
  return s;
};

afterEach(() => {
  vi.unstubAllGlobals();
  for (const m of ["host-run", "draw-debris", "host-deadline"]) vi.doUnmock("../src/render/" + m);
});

const MIB = 1024 * 1024;

describe("the unnamed-insert check reads the config tag's key, not its text", () => {
  it("asks the host for the key only", async () => {
    vi.resetModules();
    const specs: string[] = [];
    const tag = { load: (s: string) => specs.push(s), isNullObject: true };
    const slide = { shapes: { getItemOrNullObject: () => ({ tags: { getItemOrNullObject: () => tag } }) } };
    vi.doMock("../src/render/host-run", () => ({
      ppRun: async (cb: (c: unknown) => unknown) =>
        cb({ presentation: { slides: { getItemOrNullObject: () => slide } } }),
    }));
    vi.doMock("../src/render/draw-debris", () => ({
      slideShapeIds: async () => wholeSet(new Set(["old", "n0", "n1"])),
    }));
    vi.doMock("../src/render/host-deadline", () => ({ boundedSync: async () => {} }));
    const unnamed = await import("../src/render/unnamed-insert");
    await unnamed.explainUnnamedInsert({
      target: undefined,
      slideId: "s1",
      tagged: false,
      opts: { tagData: "{}" } as never,
      before: await wholeSet(new Set(["old"])),
      drawn: 2,
    });
    expect(specs.length).toBeGreaterThan(0);
    expect(specs.every((s) => s === "key")).toBe(true);
  });
});

describe("the free-placeholder read caps the placeholders whose text it asks for", () => {
  it("2000 body placeholders the host calls unsupported, 1 MiB of text each: at most 64 MiB asked", async () => {
    let bytes = 0;
    const text = "x".repeat(MIB);
    const items = Array.from({ length: 2000 }, (_, i) => ({
      type: "Placeholder",
      name: "Content Placeholder " + i,
      placeholderFormat: { type: "Content", containedType: "Unsupported", load() {} },
      textFrame: {
        textRange: {
          text,
          length: text.length,
          load(p: string) {
            if (/(^|,)text($|,)/.test(p)) bytes += text.length;
          },
          getSubstring: (from: number, count: number) => ({
            load(p: string) {
              if (/(^|,)text($|,)/.test(p)) bytes += Math.min(count, text.length - from);
            },
            text: text.substr(from, count),
          }),
        },
      },
    }));
    await emptyBodyPlaceholders({ sync: async () => {} } as never, items as never[]);
    expect(bytes).toBeLessThanOrEqual(MAX_BODY_TEXT_READS * MIB);
    expect(bytes).toBeLessThanOrEqual(64 * MIB);
  });
});
