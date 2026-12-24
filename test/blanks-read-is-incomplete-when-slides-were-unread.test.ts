import { describe, expect, it } from "vitest";
import { blanksFromSnapshots } from "../src/render/demo-deck";
import type { ReconcileOutcome } from "../src/render/deck-reconcile";

/** A blank-slide list taken from a pass that could not see some slides says nothing about those slides: it is not complete. */
const outcome = (unread?: number) =>
  ({
    snapshots: [
      { index: 0, shapes: 0, title: "One" },
      { index: 1, shapes: 5, title: "Two" },
    ],
    plan: { actions: [] },
    applied: { unstamped: 0, regrouped: 0, deleted: 0 },
    refused: 0,
    ...(unread === undefined ? {} : { unread }),
  }) as unknown as ReconcileOutcome;

describe("blanksFromSnapshots", () => {
  it("is complete when every slide in range was read", () => {
    expect(blanksFromSnapshots(outcome(0))).toMatchObject({ positions: [1], complete: true });
    expect(blanksFromSnapshots(outcome())).toMatchObject({ complete: true });
  });

  it("is not complete when slides could not be read, though it still names the blanks it saw", () => {
    expect(blanksFromSnapshots(outcome(3))).toMatchObject({ positions: [1], complete: false });
  });
});
