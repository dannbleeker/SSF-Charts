// @vitest-environment jsdom
import { readFileSync } from "node:fs";
import { beforeEach, describe, expect, it, vi } from "vitest";

/**
 * A cell typed wrong during an Insert put its note over "Working…", and the next key took it away and the whole strip with it: Stop, the
 * bar and the seconds were gone while PowerPoint was still drawing. The strip was open for as long as there was a text, not a run.
 */
type Status = typeof import("../src/taskpane/status");
let status: Status;
const at = (id: string) => document.getElementById(id)!;
const strip = () => ({
  open: !at("status-strip").hidden,
  bar: !at("status-bar").hidden,
  stop: !at("status-stop").hidden,
  says: at("host-note").textContent,
});

beforeEach(async () => {
  vi.resetModules();
  document.body.innerHTML = `<div id="status-strip" hidden><p id="host-note"></p><div id="status-bar" hidden><i></i></div><span id="status-elapsed"></span><button id="status-stop" hidden></button></div><button id="insert"></button>`;
  status = await import("../src/taskpane/status");
});

describe("a note that ends during a run", () => {
  it.each([
    ["an edit", () => (status.noteUntilEdit("Not a number.", "err"), status.editMade())],
    ["its own end", () => (status.note("Undo?", "ok"), status.dropNote("Undo?"))],
    ["a standing note's end", () => (status.note(status.CHART_LOADED_NOTE, "ok"), status.dropChartLoadedNote())],
  ])("gives the strip back to the run: %s", (_, comeAndGo) => {
    status.showStop(true);
    status.note("Working… {phase}", "busy", { phase: "grouping…" });
    status.setProgress(0.4);
    comeAndGo();
    expect(strip()).toEqual({ open: true, bar: true, stop: true, says: "Working… grouping…" });
    expect((at("status-bar").querySelector("i") as HTMLElement).style.width).toBe("40%");
    status.note("Done.", "ok");
    status.showStop(false);
    status.dropNote("Done.");
    expect(strip()).toMatchObject({ open: false, stop: false, says: "" });
  });
});

describe("a run as the pane starts it", () => {
  /** `createGuard` writes "Working…" and shows Stop after it, and an Update says nothing more until it ends. */
  const press = async () => {
    const { createGuard } = await import("../src/taskpane/action-guard");
    let end = () => {};
    const work = new Promise<void>((done) => (end = done));
    const run = createGuard(at("insert") as HTMLButtonElement)(() => work)();
    await Promise.resolve();
    return { end, run };
  };

  it("has its strip back after a note about a cell, and ends on Done", async () => {
    const { end, run } = await press();
    status.noteUntilEdit("Not a number.", "err");
    status.editMade();
    expect(strip()).toEqual({ open: true, bar: true, stop: true, says: "Working…" });
    end();
    await run;
    expect(strip()).toMatchObject({ open: true, bar: false, stop: false, says: "Done." });
  });

  it("says it is stopping when Stop is pressed over that note", async () => {
    status.onStopRequested(() => {});
    const { end, run } = await press();
    status.noteUntilEdit("Not a number.", "err");
    at("status-stop").click();
    expect(strip()).toMatchObject({ open: true, stop: true });
    expect(strip().says).toMatch(/^Stopping/);
    end();
    await run;
  });

  it("the write of Auto-update keeps its strip too, and gives it up when it ends", () => {
    status.runIs("automatic", true);
    status.note("Working… {phase}", "busy", { phase: "grouping…" });
    status.noteUntilEdit("Not a number.", "err");
    status.editMade();
    expect(strip()).toMatchObject({ open: true, says: "Working… grouping…" });
    status.note("Chart inserted.", "ok");
    status.runIs("automatic", false);
    status.dropNote("Chart inserted.");
    expect(strip().open).toBe(false);
  });

  /** Edit selected chart only reads, so it runs beside an Auto-update that is still writing. Its "Working…" came back when both were over. */
  const CLOSED = { open: false, bar: false, stop: false, says: "" };
  const loaded = () => status.note(status.CHART_LOADED_NOTE, "ok");

  it("beside an Auto-update that outlasts it", async () => {
    status.runIs("automatic", true);
    const { end, run } = await press();
    loaded();
    end();
    await run;
    status.dropChartLoadedNote();
    expect(strip()).toEqual(CLOSED);
    status.runIs("automatic", false);
    expect(strip()).toEqual(CLOSED);
  });

  it("beside an Auto-update that ends first", async () => {
    status.runIs("automatic", true);
    status.note("Rebuilding that slide…", "busy");
    const { end, run } = await press();
    status.runIs("automatic", false);
    status.noteUntilEdit("Not a number.", "err");
    status.editMade();
    expect(strip()).toEqual({ open: true, bar: true, stop: true, says: "Working…" });
    loaded();
    end();
    await run;
    status.dropChartLoadedNote();
    expect(strip()).toEqual(CLOSED);
  });

  it("leaves no busy note when nothing runs", () => {
    status.runIs("automatic", true);
    status.note("Rebuilding that slide…", "busy");
    status.runIs("automatic", false);
    expect(strip()).toEqual(CLOSED);
  });
});

const css = readFileSync("src/taskpane/taskpane.css", "utf8");

/** Text for a screen reader is absolute; placed against the page it made the page longer than the pane, and going to it scrolled the pane away. */
it("the scrolling middle holds what is absolute in it", () => {
  expect(css).toMatch(/\n\.scroll\s*\{[^}]*position:\s*relative/);
});

/** Beside 92 points of sticky labels, a cell in a box of 112 showed 19 points of its 80. */
it("the labels of a wide sheet do not stick in a pane at 200%", () => {
  const narrow = css.split("@media (max-width: 260px)").slice(1);
  expect(narrow.some((rule) => /^[^@]*\.datasheet td:first-child\s*\{\s*left:\s*auto/.test(rule))).toBe(true);
  expect(narrow.some((rule) => /^[^@]*\.sheet-scroll\.wide\s*\{\s*scroll-padding-left:\s*0/.test(rule))).toBe(true);
});

/** The question over the buttons had its last answers under the edge of a low pane, with nothing to scroll. */
it("the slow-insert question scrolls where it does not fit, and the middle gives way before it does", () => {
  expect(css).toMatch(/\n\.slow-offer\s*\{[^}]*flex:\s*0 1 auto;[^}]*overflow-y:\s*auto/);
  expect(css).toMatch(/\n\.scroll\s*\{[^}]*flex:\s*1 1 0/);
});

/** At 200% a pane is 350 points high, and the header, the tabs and the buttons left 69 of them. */
it("a low pane gives up the header's two small lines", () => {
  const low = css.split("@media (max-height: 460px)").slice(1);
  expect(
    low.some((rule) =>
      /^[^@]*\.tagline,\s*\.pane-header \.build-stamp:not\(\.stale\)\s*\{\s*display:\s*none/.test(rule),
    ),
  ).toBe(true);
});
