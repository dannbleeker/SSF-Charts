// @vitest-environment jsdom
/**
 * "N of its shapes could not be removed" is a claim: the add-in saw them and the delete failed. A stray the host would not
 * resolve by id was neither seen nor deleted (PowerPoint for the web, 2026-12-23: a delete nobody answered, then a rollback,
 * and the note said "30 of its shapes could not be removed" over a slide that held none). It is "may remain".
 */
import { afterEach, describe, expect, it, vi } from "vitest";
import { installHost, makeSlide } from "./helpers/office-host";

afterEach(() => vi.unstubAllGlobals());

describe("the wreckage sweep's account of ids the host will not resolve", () => {
  it("counts them as unconfirmed (may remain), not as shapes that could not be removed", async () => {
    const slides = [makeSlide("s1")];
    installHost(slides, [], slides[0]);
    const U = await import("../src/render/shape-sweep");
    const report = { unconfirmed: 0 };
    const swept = await U.deleteShapesById("s1", ["gone-1", "gone-2", "gone-3"], report);
    expect(swept).toBe(0);
    expect(report.unconfirmed).toBe(3);
  });

  it("counts them all as unconfirmed when the slide itself will not resolve", async () => {
    installHost([makeSlide("s1")]);
    const U = await import("../src/render/shape-sweep");
    const report = { unconfirmed: 0 };
    expect(await U.deleteShapesById("no-such-slide", ["a", "b"], report)).toBe(0);
    expect(report.unconfirmed).toBe(2);
  });

  it("ends on a host that never answers, with all of them unconfirmed", async () => {
    installHost([makeSlide("s1")]);
    const { _setReadbackTimeoutForTest } = await import("../src/render/host-timing");
    _setReadbackTimeoutForTest(50);
    (globalThis as unknown as { PowerPoint: { run: unknown } }).PowerPoint.run = (f: (c: unknown) => unknown) => {
      const slide = { load: () => {}, isNullObject: false };
      return f({ presentation: { slides: { getItemOrNullObject: () => slide } }, sync: () => new Promise(() => {}) });
    };
    const U = await import("../src/render/shape-sweep");
    const report = { unconfirmed: 0 };
    expect(await U.deleteShapesById("s1", ["a", "b"], report)).toBe(0);
    expect(report.unconfirmed).toBe(2);
    _setReadbackTimeoutForTest(90_000);
  });

  it("CONTROL: a stray the host does resolve is deleted and counted swept", async () => {
    const slides = [makeSlide("s1")];
    const { makeShape } = await import("./helpers/office-host");
    const shape = makeShape("Rectangle", "rect", { left: 0, top: 0, width: 10, height: 10 });
    (slides[0] as unknown as { created: { push(s: unknown): void } }).created.push(shape);
    installHost(slides, [], slides[0]);
    const U = await import("../src/render/shape-sweep");
    const report = { unconfirmed: 0 };
    const swept = await U.deleteShapesById("s1", [shape.id], report);
    expect(swept).toBe(1);
    expect(report.unconfirmed).toBe(0);
  });
});
