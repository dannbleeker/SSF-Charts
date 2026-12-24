// @vitest-environment jsdom
import { describe, expect, it } from "vitest";
import { installHost, makeSlide } from "./helpers/office-host";
import { $, bootPane } from "./helpers/pane-boot";

// "Host answered late — … eventually SUCCEEDED" used to replace whatever the action ended on, even an insert that left
// nothing or "Nothing was changed … Try again". The late answer is a diagnostic: traced, and shown only after an error
// outcome, in words that do not claim the chart landed.
describe("a call the pane gave up on answers late", () => {
  async function boot() {
    installHost([makeSlide("s1")]);
    await bootPane();
    return await import("../src/taskpane/status");
  }
  const text = () => $("host-note").textContent ?? "";

  it("leaves a settled success note alone, through the real late-sync path", async () => {
    const S = await boot();
    const { withTimeout } = await import("../src/render/host-deadline");
    S.note("Inserted 1 chart, on its own slide.", "ok");
    const slow = new Promise<void>((resolve) => setTimeout(resolve, 40));
    await expect(withTimeout(slow, 5, "moving the shape")).rejects.toBeDefined();
    await new Promise((r) => setTimeout(r, 120));
    expect(text()).toBe("Inserted 1 chart, on its own slide.");
  });

  it("leaves a busy note alone: the action has not said how it ended", async () => {
    const S = await boot();
    S.note("Working…", "busy");
    S.noteLateAnswer();
    expect(text()).toBe("Working…");
  });

  it("keeps an error outcome first and adds the late answer without saying the chart landed", async () => {
    const S = await boot();
    S.note("Nothing was changed. Try again.", "err");
    S.noteLateAnswer();
    expect(text()).toMatch(/^Nothing was changed\. Try again\. PowerPoint answered late, after/);
    expect(text()).toMatch(/Check the slide before trying again/);
    // A second late answer adds nothing.
    const once = text();
    S.noteLateAnswer();
    expect(text()).toBe(once);
  });
});
