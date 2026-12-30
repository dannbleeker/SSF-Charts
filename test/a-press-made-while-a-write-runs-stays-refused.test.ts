import { describe, expect, it, vi } from "vitest";

const listChartsInSelection = vi.fn();
vi.mock("../src/render/powerpoint", () => ({ listChartsInSelection, loadChartFromTarget: vi.fn() }));
vi.mock("../src/taskpane/write-turn", () => ({ writeInFlight: () => true }));
vi.mock("../src/taskpane/edit-target", () => ({ followPressed: (held: unknown) => held }));

describe("a press that waits behind a write", () => {
  it.each([
    ["a chart inside a group the person made", { charts: [], nested: 1, overBudget: 0 }],
    ["too many settings for one read", { charts: [], nested: 0, overBudget: 2 }],
  ])("stays refused for %s, and reads nothing selected later", async (_, found) => {
    listChartsInSelection.mockResolvedValue(found);
    const { selectionAtPress } = await import("../src/taskpane/pressed-selection");
    expect(await selectionAtPress().charts()).toEqual({
      charts: 0,
      nested: found.nested,
      overBudget: found.overBudget,
    });
  });

  it("does not turn to another selection, nor call a chart lost, when it could not read its own", async () => {
    listChartsInSelection.mockRejectedValue(new Error("no answer"));
    const { selectionAtPress } = await import("../src/taskpane/pressed-selection");
    expect(await selectionAtPress().charts()).toBe("unread");
  });
});
