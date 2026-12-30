// @vitest-environment jsdom
import { beforeEach, expect, it, vi } from "vitest";

const note = vi.fn();
vi.mock("../src/taskpane/status", () => ({ note }));

beforeEach(() => note.mockClear());

it.each([
  [{ charts: 1, nested: 1, overBudget: 0 }, /charts are selected/],
  [{ charts: 0, nested: 1, overBudget: 0 }, /inside a group you made/],
  [{ charts: 0, nested: 0, overBudget: 1 }, /The selected chart is too large to read/],
  [{ charts: 1, nested: 0, overBudget: 1 }, /charts are selected/],
  [{ charts: 0, nested: 0, overBudget: 2 }, /charts are selected/],
])("says %o", async (found, sentence) => {
  const { sayRefusedSelection } = await import("../src/taskpane/selection-load");
  sayRefusedSelection(found);
  expect(note.mock.calls[0][0]).toMatch(sentence);
});
