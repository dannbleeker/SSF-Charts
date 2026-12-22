// @vitest-environment jsdom
import { afterEach, describe, expect, it, vi } from "vitest";
import { readFileSync } from "fs";
import { faults, failSyncsOn, installHost, makeSlide, trips } from "./helpers/office-host";
import { sampleConfig } from "../src/core/samples";

const $ = <T extends HTMLElement>(id: string) => document.getElementById(id) as T;
const sleep = (ms: number) => new Promise((r) => setTimeout(r, ms));
async function bootPane() {
  const O = (globalThis as any).Office;
  O.onReady = (cb: () => void) => cb();
  O.PlatformType = { OfficeOnline: "OfficeOnline", PC: "PC", Mac: "Mac" };
  O.context.displayLanguage = "en-US";
  O.context.diagnostics = { platform: "PC" };
  window.history.replaceState({}, "", "/taskpane.html");
  const parsed = new DOMParser().parseFromString(readFileSync("src/taskpane/taskpane.html", "utf8"), "text/html");
  parsed.querySelectorAll("script").forEach((s) => s.remove());
  document.body.innerHTML = parsed.body.innerHTML;
  vi.resetModules();
  const app = await import("../src/taskpane/app");
  await app.harnessReady;
  await sleep(20);
}
afterEach(() => {
  faults.failSyncOn = 0;
  failSyncsOn.clear();
});

/** One Insert with the host refusing the sync `k` round-trips from now (and the `extra` after it). */
async function insertRefusedAt(k: number, extra = 0) {
  const slide = makeSlide("s1");
  installHost([slide]);
  await bootPane();
  ($("json-io") as HTMLTextAreaElement).value = JSON.stringify(sampleConfig("clustered"));
  $("json-import").click();
  failSyncsOn.clear();
  const from = trips.syncs + k;
  for (let i = 0; i <= extra; i++) failSyncsOn.add(from + i);
  $("insert").click();
  await sleep(30);
  for (let i = 0; i < 400 && $<HTMLButtonElement>("insert").disabled; i++) await sleep(10);
  failSyncsOn.clear();
  const live = slide.created.filter((s: any) => !s.deleted);
  const tagged = live.filter((s: any) => s.tagStore?.get("POWERCHART_CONFIG"));
  return { slide, live, tagged, note: $("host-note").textContent ?? "" };
}

describe("a fresh Insert the host refuses part-way", () => {
  it("takes back the shapes it had drawn, so a second Insert does not land beside them", async () => {
    // The sweep itself needs a few round-trips; the search runs without a fault on them, which only
    // moves where the first refusal lands. Pick the draw's own refusal, then check the slide.
    let found = -1;
    for (let k = 1; k <= 12 && found < 0; k++) {
      const r = await insertRefusedAt(k);
      if (/Failed/.test(r.note) && r.slide.created.length > 0 && !r.tagged.length) {
        found = k;
        expect(r.live.length, `a failed Insert left ${r.live.length} loose, untagged shapes on the slide`).toBe(0);
      }
    }
    expect(found, "no refusal landed part-way through the drawing").toBeGreaterThan(0);
  }, 60000);

  it("says the shapes remain when the sweep is refused too", async () => {
    // A host that stalls keeps stalling: the refusal and the next few round-trips, the sweep's among them.
    let found = -1;
    for (let k = 1; k <= 12 && found < 0; k++) {
      const r = await insertRefusedAt(k, 8);
      if (/Failed/.test(r.note) && r.live.length > 0 && !r.tagged.length) {
        found = k;
        expect(r.note, "the note must not hide that the partial chart is still on the slide").toMatch(/remain/i);
      }
    }
    expect(found, "no stall left shapes behind").toBeGreaterThan(0);
  }, 60000);
});
