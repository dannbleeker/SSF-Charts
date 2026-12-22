import { describe, expect, it } from "vitest";
import { MAX_PART_IDS, partIdsOf } from "../src/render/chart-tags";

const tag = (v: unknown) => ({ value: JSON.stringify(v), isNullObject: false }) as never;

describe("the parts list a chart's anchor carries", () => {
  it("keeps every part of a legitimate chart far past 5000 shapes (a 100 x 100 heatmap and more)", () => {
    const ids = Array.from({ length: 40_000 }, (_, i) => "s" + (i + 2));
    expect(partIdsOf(tag(ids))!.length).toBe(40_000);
  });

  it("covers a slide of 100,000 shapes (a slide cannot hold the engine ceiling of 4096 x 256)", () => {
    expect(MAX_PART_IDS).toBeGreaterThanOrEqual(100_000);
  });

  it("lists each id once", () => {
    expect(partIdsOf(tag(["s2", "s3", "s2", "s3", "s4"]))).toEqual(["s2", "s3", "s4"]);
  });

  it("never lists the anchor itself as one of its own parts", () => {
    expect(partIdsOf(tag(["s1", "s2", "s1", "s3"]), "s1")).toEqual(["s2", "s3"]);
    expect(partIdsOf(tag(["s1", "s1"]), "s1")).toBeUndefined();
  });
});
