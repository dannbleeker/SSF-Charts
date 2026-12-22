import { describe, expect, it } from "vitest";
import { BoxHash, gridCellFor, gridCellRobust } from "../src/core/grid";

const sizes = (n: number, w: number, h: number) => Array.from({ length: n }, () => ({ w, h }));

describe("gridCellRobust", () => {
  it("is the widest box when the boxes are alike", () => {
    expect(gridCellRobust(sizes(10, 40, 12))).toBe(gridCellFor(sizes(10, 40, 12)));
  });

  it("follows a typical box, not the one wide one", () => {
    const boxes = [...sizes(99, 40, 12), { w: 7000, h: 14 }];
    expect(gridCellFor(boxes)).toBe(7000);
    expect(gridCellRobust(boxes)).toBeLessThan(200);
  });

  it("never lets the widest box cover more than 49 cells either way", () => {
    for (const wide of [100, 1000, 7000, 1e6]) {
      const boxes = [...sizes(99, 8, 8), { w: wide, h: wide }];
      expect(wide / gridCellRobust(boxes)).toBeLessThanOrEqual(48 + 1e-9);
    }
  });

  it("has the floor, and passes a non-finite size through as gridCellFor does", () => {
    expect(gridCellRobust([])).toBe(8);
    expect(gridCellRobust([{ w: 3, h: 4 }])).toBe(8);
    expect(gridCellRobust([{ w: Infinity, h: 4 }, ...sizes(5, 10, 10)])).toBe(Infinity);
  });

  it("finds the same overlaps as a scan, whichever cells it and the neighbourhood use", () => {
    const boxes = [
      ...sizes(60, 30, 10).map((b, i) => ({ ...b, x: (i % 10) * 35, y: Math.floor(i / 10) * 14 })),
      { x: 0, y: 0, w: 900, h: 20 },
    ];
    const hash = new BoxHash<(typeof boxes)[number]>(gridCellRobust(boxes), gridCellFor(boxes));
    for (const b of boxes) hash.insert(b, b);
    const hit = (a: (typeof boxes)[number], b: (typeof boxes)[number]) =>
      a.x < b.x + b.w && a.x + a.w > b.x && a.y < b.y + b.h && a.y + a.h > b.y;
    for (let y = -5; y < 100; y += 7)
      for (let x = -5; x < 400; x += 11) {
        const q = { x, y, w: 20, h: 9 };
        expect(hash.some(q, (b) => hit(q, b))).toBe(boxes.some((b) => hit(q, b)));
      }
  });
});

describe("BoxHash.nearby", () => {
  it("returns what shares a cell of the neighbourhood grid, a superset of what touches", () => {
    const a = { x: 0, y: 0, w: 10, h: 10 };
    const far = { x: 90, y: 90, w: 10, h: 10 };
    const hash = new BoxHash<typeof a>(10, 100);
    hash.insert(a, a);
    hash.insert(far, far);
    const seen: (typeof a)[] = [];
    hash.nearby({ x: 40, y: 40, w: 5, h: 5 }, (b) => (seen.push(b), false));
    expect(seen).toContain(a);
    expect(seen).toContain(far);
    const fine: (typeof a)[] = [];
    hash.some({ x: 40, y: 40, w: 5, h: 5 }, (b) => (fine.push(b), false));
    expect(fine).toEqual([]);
  });
});
