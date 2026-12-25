// @vitest-environment jsdom
import { readFileSync } from "node:fs";
import { afterEach, describe, expect, it } from "vitest";
import { installHost, makeSlide } from "./helpers/office-host";
import { $, bootPane, sleep } from "./helpers/pane-boot";

const note = () => $("host-note").textContent ?? "";
const css = readFileSync("src/taskpane/taskpane.css", "utf8");
const UNDO = "Press Undo (Ctrl+Z) to bring the picture back, then check the slide.";

const office = () => (globalThis as unknown as { Office: { context: { platform?: string } } }).Office;
const realPlatform = Object.getOwnPropertyDescriptor(Navigator.prototype, "platform");
afterEach(() => {
  delete (navigator as unknown as Record<string, unknown>).platform;
  if (realPlatform) Object.defineProperty(Navigator.prototype, "platform", realPlatform);
});
function platforms(office_: string | undefined, browser: string) {
  office().context.platform = office_;
  Object.defineProperty(navigator, "platform", { value: browser, configurable: true });
}

describe("Cmd or Ctrl: only Office's PC and Mac decide", () => {
  it.each([
    ["OfficeOnline", "MacIntel", "Cmd+Z"],
    ["OfficeOnline", "Win32", "Ctrl+Z"],
    ["OfficeOnline", "iPad", "Cmd+Z"],
    [undefined, "MacIntel", "Cmd+Z"],
    ["PC", "MacIntel", "Ctrl+Z"],
    ["Mac", "Win32", "Cmd+Z"],
    ["Universal", "iPad", "Cmd+Z"],
  ])("Office says %s, the browser %s: %s", async (reported, browser, said) => {
    installHost([makeSlide("s1")]);
    await bootPane();
    const { t } = await import("../src/taskpane/i18n");
    const was = office().context.platform;
    try {
      platforms(reported, browser);
      expect(t(UNDO)).toContain(said);
    } finally {
      office().context.platform = was;
    }
  });
});

describe("a standing 'edits update it' note ends with the target it described", () => {
  it.each([
    "Chart loaded — edits will update it in place.",
    "Chart loaded — press Update chart to change it on the slide.",
    "Exploded to native shapes — edits now update them in place.",
    "Exploded to native shapes — press Update chart to change them on the slide.",
  ])("%s", async (text) => {
    installHost([makeSlide("s1")]);
    await bootPane();
    const { note: say, dropChartLoadedNote } = await import("../src/taskpane/status");
    say(text, "ok");
    expect(note()).toBe(text);
    dropChartLoadedNote();
    expect(note()).toBe("");
  });

  it("leaves another note alone", async () => {
    installHost([makeSlide("s1")]);
    await bootPane();
    const { note: say, dropChartLoadedNote } = await import("../src/taskpane/status");
    say("Done.", "ok");
    dropChartLoadedNote();
    expect(note()).toBe("Done.");
  });
});

describe("the slow-insert offer's buttons wrap in the pinned area", () => {
  it("is a wrapping flex row", () => {
    expect(css).toMatch(/\.slow-offer-row \{[^}]*flex-wrap: wrap/);
  });
});

describe("typing in the JSON box ends a note about what it held", () => {
  it("takes away a red 'Invalid JSON' at the first keystroke, and only that note", async () => {
    installHost([makeSlide("s1")]);
    await bootPane();
    const box = $<HTMLTextAreaElement>("json-io");
    box.value = "{ nope";
    $("json-import").click();
    await sleep(300);
    expect(note()).toContain("Invalid JSON");
    box.value = "{ nope }";
    box.dispatchEvent(new Event("input"));
    expect(note()).toBe("");
    const { note: say } = await import("../src/taskpane/status");
    say("Done.", "ok");
    box.dispatchEvent(new Event("input"));
    expect(note()).toBe("Done.");
  });

  it("ends the clipboard-blocked link note too, from the one listener", async () => {
    installHost([makeSlide("s1")]);
    await bootPane();
    Object.defineProperty(navigator, "clipboard", {
      value: { writeText: () => Promise.reject(new Error("blocked")) },
      configurable: true,
    });
    $("copy-link").click();
    await sleep(100);
    expect(note()).toContain("Clipboard blocked");
    $<HTMLTextAreaElement>("json-io").dispatchEvent(new Event("input"));
    expect(note()).toBe("");
  });
});
