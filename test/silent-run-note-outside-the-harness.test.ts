// @vitest-environment jsdom
import { afterAll, describe, expect, it, vi } from "vitest";
import { $, bootPane, sleep } from "./helpers/pane-boot";
import { installHost, makeSlide } from "./helpers/office-host";

afterAll(async () => {
  await sleep(250);
});

async function silentNote(withRun: boolean): Promise<string> {
  installHost([makeSlide("s1")]);
  await bootPane();
  const { startElapsed, stopElapsed } = await import("../src/taskpane/status");
  const crash = await import("../src/taskpane/crashlog");
  const { setTracing } = await import("../src/core/trace");
  setTracing(false);
  vi.useFakeTimers();
  try {
    if (withRun) crash.beginCrashLog({ build: "b", host: "h", label: "l" });
    startElapsed();
    vi.advanceTimersByTime(61_000);
    return $("host-note").textContent ?? "";
  } finally {
    stopElapsed();
    crash._resetCrashLogForTest();
    vi.useRealTimers();
  }
}

describe("The note for a host that has gone silent", () => {
  it("prints no asterisks and names no button in an ordinary action", async () => {
    const text = await silentNote(false);
    expect(text).toMatch(/has not answered for 60s/);
    expect(text).not.toContain("*");
    expect(text).not.toContain("Download the crashed run");
  });

  it("offers the crashed run's download only during a test run", async () => {
    const text = await silentNote(true);
    expect(text).not.toContain("*");
    expect(text).toContain("Download the crashed run");
  });
});
