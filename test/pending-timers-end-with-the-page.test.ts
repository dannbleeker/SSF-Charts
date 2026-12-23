import { describe, expect, it } from "vitest";
import { cancelPendingTimers, trackTimers } from "./helpers/pending-timers";

/** A timer the pane armed must not run after the test file's page is gone (see `helpers/pending-timers.ts`). */
const wait = (ms: number) => new Promise((done) => setTimeout(done, ms));

describe("the timers a test file leaves armed", () => {
  it("are cancelled, and one that has run is not counted", async () => {
    const page = { setTimeout: globalThis.setTimeout };
    trackTimers(page);
    cancelPendingTimers();
    const ran: string[] = [];
    page.setTimeout(() => ran.push("early"), 1);
    await wait(20);
    page.setTimeout(() => ran.push("late"), 30);
    expect(cancelPendingTimers()).toBe(1);
    await wait(60);
    expect(ran).toEqual(["early"]);
  });

  it("still pass their arguments and can be cancelled by hand (control)", async () => {
    const page = { setTimeout: globalThis.setTimeout };
    trackTimers(page);
    const got: unknown[] = [];
    page.setTimeout((a: number, b: number) => got.push(a, b), 1, 7, 8);
    clearTimeout(page.setTimeout(() => got.push("no"), 1));
    await wait(20);
    expect(got).toEqual([7, 8]);
  });
});
