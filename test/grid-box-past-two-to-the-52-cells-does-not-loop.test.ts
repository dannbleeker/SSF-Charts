// @vitest-environment node
import { Worker } from "node:worker_threads";
import { fileURLToPath } from "node:url";
import { describe, expect, it } from "vitest";

/**
 * `forEachCell` walked a box's cells with `gx++`. Past 2^52 cells a step of one no longer changes a double,
 * so a box at x = 1e300 whose span was small enough to walk never left the loop: `BoxHash.some` and
 * `FillIndex.fillAt(1e300, …)` hung. No built chart hands the index such a box, but an unending loop is
 * not something a sync test can fail on, so the call runs in a worker that is given two seconds.
 */
const GRID = fileURLToPath(new URL("../src/core/grid.ts", import.meta.url));

function finishes(body: string): Promise<boolean> {
  const src = `
    const { parentPort } = require("node:worker_threads");
    import(${JSON.stringify("file:///" + GRID.replace(/\\/g, "/"))}).then((m) => {
      ${body}
      parentPort.postMessage("done");
    });`;
  return new Promise((resolve) => {
    const w = new Worker(src, { eval: true });
    const timer = setTimeout(() => {
      void w.terminate();
      resolve(false);
    }, 2000);
    w.on("message", () => {
      clearTimeout(timer);
      void w.terminate();
      resolve(true);
    });
    w.on("error", () => {
      clearTimeout(timer);
      resolve(false);
    });
  });
}

describe("a box past 2^52 cells", () => {
  it("is inserted and asked about without looping", async () => {
    const ok = await finishes(`
      const h = new m.BoxHash(10);
      h.insert({ x: 1e300, y: 5, w: 30, h: 10 }, "far");
      h.some({ x: 1e300, y: 5, w: 30, h: 10 }, () => false);
      h.insert({ x: 5, y: -1e300, w: 30, h: 10 }, "low");`);
    expect(ok, "the far box returned").toBe(true);
  }, 10000);

  it("still answers for an ordinary box in the same index", async () => {
    const ok = await finishes(`
      const h = new m.BoxHash(10);
      h.insert({ x: 1e300, y: 5, w: 30, h: 10 }, "far");
      h.insert({ x: 0, y: 0, w: 10, h: 10 }, "near");
      if (!h.some({ x: 2, y: 2, w: 2, h: 2 }, (v) => v === "near")) throw new Error("lost the near box");`);
    expect(ok, "the near box is still found").toBe(true);
  }, 10000);
});
