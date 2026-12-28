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
    const first = guard(async () => {
      await Promise.resolve();
      R.requestStop();
      throw Object.assign(new Error("Stopped."), { __powerchartStopped: true });
    })();
    let ran = false;
    const queued = guard(async () => void (ran = true))();
    await Promise.all([first, queued]);
    expect(ran, "an action that waited does not start after a Stop").toBe(false);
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
