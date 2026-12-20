// @vitest-environment jsdom
import { describe, expect, it } from "vitest";
import { installHost, makeSlide } from "./helpers/office-host";
import { $, bootPane } from "./helpers/pane-boot";

/**
 * A STOP IS SAID ONCE ON THE NOTE.
 *
 * A second action queued behind a long Update returns early on the set stop flag. Its guard used to append its own
 * "Stopped — anything already drawn was kept." to the first action's "Stopped — the chart was removed and not
 * redrawn.", and the two sentences contradict each other.
 */

const stoppedCount = (): number => (($("host-note").textContent ?? "").match(/Stopped/g) ?? []).length;

describe("the Stop sentence", () => {
  it("is not appended to a Stop note a thrown stop already posted, by a concurrent action that returns", async () => {
    installHost([makeSlide("s1")]);
    await bootPane();
    const { createGuard } = await import("../src/taskpane/action-guard");
    const R = await import("../src/render/powerpoint");
    const guard = createGuard(document.createElement("button"));
    let release!: () => void;
    const gate = new Promise<void>((r) => (release = r));
    const queued = guard(async () => {
      await gate;
    })();
    const first = guard(async () => {
      R.requestStop();
      throw Object.assign(new Error("Stopped."), { __powerchartStopped: true });
    })();
    await first;
    release();
    await queued;
    expect(stoppedCount()).toBe(1);
  });

  it("is said once when two nested guards both notice the same stop", async () => {
    installHost([makeSlide("s1")]);
    await bootPane();
    const { createGuard } = await import("../src/taskpane/action-guard");
    const { note } = await import("../src/taskpane/status");
    const R = await import("../src/render/powerpoint");
    const guard = createGuard(document.createElement("button"));
    const inner = guard(async () => {
      note("Inserted 1 chart.", "ok");
      R.requestStop();
    });
    await guard(async () => {
      await inner();
    })();
    expect(stoppedCount()).toBe(1);
  });

  it("is said again by a later action that is stopped after a new note", async () => {
    installHost([makeSlide("s1")]);
    await bootPane();
    const { createGuard } = await import("../src/taskpane/action-guard");
    const { note } = await import("../src/taskpane/status");
    const R = await import("../src/render/powerpoint");
    const guard = createGuard(document.createElement("button"));
    await guard(async () => {
      R.requestStop();
    })();
    expect(stoppedCount()).toBe(1);
    await guard(async () => {
      note("Inserted 2 charts.", "ok");
      R.requestStop();
    })();
    expect($("host-note").textContent).toMatch(/Inserted 2 charts\..*Stopped/);
    expect(stoppedCount()).toBe(1);
  });
});
