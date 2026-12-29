// @vitest-environment jsdom
/**
 * After Stop the note said "Working…" until the run ended, though the button already read "Stopping…". The note says it is
 * stopping, a progress tick written after the press says it too (it does not bring "Working…" back), and the note a finished run
 * writes replaces it, as does the next action.
 */
import { beforeEach, describe, expect, it, vi } from "vitest";

const hostNote = () => document.getElementById("host-note")!.textContent;
type Status = typeof import("../src/taskpane/status");
let status: Status;

beforeEach(async () => {
  vi.resetModules();
  document.body.innerHTML = `<div id="status-strip" hidden><p id="host-note"></p><div id="status-bar"><i></i></div><span id="status-elapsed"></span><button id="status-stop" hidden></button></div><button id="insert"></button>`;
  status = await import("../src/taskpane/status");
});

describe("the note after Stop is pressed", () => {
  it("says it is stopping, also over a later progress tick", () => {
    const stopped = vi.fn();
    status.onStopRequested(stopped);
    status.showStop(true);
    status.note("Working… 2 of 5", "busy");
    document.getElementById("status-stop")!.click();
    expect(stopped).toHaveBeenCalled();
    expect(hostNote()).toMatch(/^Stopping/);
    status.note("Working… 3 of 5", "busy");
    expect(hostNote(), "a progress tick brought Working back").toMatch(/^Stopping/);
  });

  it("lets the note a finished run writes replace it", () => {
    status.onStopRequested(() => {});
    status.showStop(true);
    status.note("Working…", "busy");
    document.getElementById("status-stop")!.click();
    status.note("Stopped — anything already drawn was kept.", "ok");
    expect(hostNote()).toBe("Stopped — anything already drawn was kept.");
    status.showStop(false);
    status.showStop(true);
    status.note("Working…", "busy");
    expect(hostNote(), "the next busy note still said Stopping").toBe("Working…");
  });

  it("stays when a note about something else comes and goes", () => {
    status.onStopRequested(() => {});
    status.showStop(true);
    status.note("Working… 2 of 5", "busy");
    status.noteUntilEdit("That is not a number.", "err");
    document.getElementById("status-stop")!.click();
    expect(hostNote(), "Stop over a note about a cell").toMatch(/^Stopping/);
    status.noteUntilEdit("That is not a number.", "err");
    status.note("Working… 3 of 5", "busy");
    expect(hostNote()).toMatch(/^Stopping/);
  });

  it("leaves a settled note alone when Stop is pressed over it", () => {
    status.onStopRequested(() => {});
    status.showStop(true);
    status.note("Chart inserted.", "ok");
    document.getElementById("status-stop")!.click();
    expect(hostNote()).toBe("Chart inserted.");
  });
});
