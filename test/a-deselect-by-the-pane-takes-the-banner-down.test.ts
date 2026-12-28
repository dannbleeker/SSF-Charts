// @vitest-environment jsdom
import { beforeEach, expect, it, vi } from "vitest";

const host = vi.hoisted(() => ({ moved: true }));
vi.mock("../src/render/powerpoint", async (real) => ({
  ...(await real<object>()),
  dropShapeSelection: async () => host.moved,
}));

import { deselectShapes, selectionIs } from "../src/taskpane/selection-banner";
import type { EditTarget } from "../src/render/powerpoint";

const chart = { slideId: "s1", shapeId: "a" } as unknown as EditTarget;
const shown = () => document.getElementById("selection-banner")!.style.display !== "none";

beforeEach(() => {
  document.body.innerHTML = `<div id="selection-banner" style="display:none"><button>Edit it</button></div>`;
});

/** "Insert as new" deselects the chart, lets go of it, and offered it for editing until the next read of the selection was back. */
it.each([
  [true, false],
  [false, true],
])("the selection dropped before a draw: %s, the banner still up: %s", async (moved, up) => {
  selectionIs(chart);
  expect(shown()).toBe(true);
  host.moved = moved;
  await deselectShapes();
  expect(shown()).toBe(up);
});
