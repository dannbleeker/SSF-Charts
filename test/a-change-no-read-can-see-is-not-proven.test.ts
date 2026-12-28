// @vitest-environment jsdom
import { afterEach, expect, it, vi } from "vitest";
import type { SceneNode } from "../src/core/scene";
import { settleHalfWrite, type Reread } from "../src/render/half-write";
import type { WriteStarted } from "../src/render/shape-evidence";
import { CHART_TAG } from "../src/render/powerpoint";
import { installHost, makeSlide } from "./helpers/office-host";

/**
 * An update that only changed alignment stopped part-way: every attribute a read answers is the same before and after, so
 * the read proves nothing, and the chart must not be called finished until the change has been written again and answered.
 */
afterEach(() => vi.unstubAllGlobals());

const node = (align: string): SceneNode =>
  ({ kind: "text", x: 1, y: 2, w: 50, h: 12, text: "a", fontSize: 10, color: "#000000", align, name: "t" }) as never;

function stopped(): { w: WriteStarted; reread: Reread } {
  installHost([makeSlide("s1")]);
  const scene = (align: string) => ({ width: 100, height: 100, nodes: [node(align)] });
  const tag = { isNullObject: false, value: "new", load: () => {} };
  const old = { id: "g", tags: { getItemOrNullObject: () => tag, add: () => {} }, load: () => {} };
  const w = {
    it: { scene: scene("center"), target: { slideId: "s1", shapeId: "g" }, opts: { tagData: "new" } },
    was: { config: "old", scene: "f" },
    prev: scene("left"),
    plan: { changed: [0], parts: [["align"]] },
    dx: 0,
    dy: 0,
    opts: {},
    healing: false,
    cornerMayMove: false,
  } as unknown as WriteStarted;
  expect(CHART_TAG).toBeTruthy();
  const shape = { id: "a", load: () => {}, textFrame: { textRange: { font: {} } } };
  return { w, reread: async () => ({ old, shapes: [shape] }) as never };
}

it("is not called finished on a read alone", async () => {
  const { w, reread } = stopped();
  expect((await settleHalfWrite(w, reread, false)).verdict).toBe("unreadable");
});

it("is finished once the change was written again and answered", async () => {
  const { w, reread } = stopped();
  expect((await settleHalfWrite(w, reread, true)).verdict).toBe("new");
});
