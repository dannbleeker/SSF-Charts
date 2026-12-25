// @vitest-environment jsdom
import { afterAll, afterEach, describe, expect, it, vi } from "vitest";
import { readFileSync } from "node:fs";
import { $, bootPane, exportCfg, sleep } from "./helpers/pane-boot";
import { installHost, makeSlide } from "./helpers/office-host";

/**
 * A config with no `kind` is a chart (the JSON box takes it as stacked, and the manual says links do too).
 *  - a `#c=` link with one was ignored without a word; it opens, or is refused in words like any link that is no chart;
 *  - "Chart loaded from a shared link." was cleared by the first preview before anyone could read it;
 *  - Import style said "it has no style field in it" of such a config instead of "that is a chart config".
 */
afterAll(async () => {
  await sleep(250);
});
afterEach(() => {
  window.localStorage.clear();
  window.location.hash = "";
  vi.resetModules();
});

async function reopen(hash: string) {
  installHost([makeSlide("s1")]);
  await bootPane();
  window.location.hash = hash;
  const parsed = new DOMParser().parseFromString(readFileSync("src/taskpane/taskpane.html", "utf8"), "text/html");
  parsed.querySelectorAll("script").forEach((s) => s.remove());
  document.body.innerHTML = parsed.body.innerHTML;
  vi.resetModules();
  const app = await import("../src/taskpane/app");
  await app.harnessReady;
  await sleep(100);
}
const enc = (o: unknown) => "#c=" + btoa(encodeURIComponent(JSON.stringify(o)));
const data = { categories: ["A", "B"], series: [{ name: "S", values: [3, 4] }] };

describe("a shared link whose chart has no kind", () => {
  it("opens as the JSON box opens it, and says so where it can be read", async () => {
    await reopen(enc({ title: "NO KIND", data }));
    expect(exportCfg().title).toBe("NO KIND");
    expect(exportCfg().kind).toBe("stacked");
    expect($("host-note").textContent).toBe("Chart loaded from a shared link.");
  }, 60_000);

  it('a link with a kind keeps its "loaded" note through the first preview', async () => {
    await reopen(enc({ kind: "clustered", title: "WITH KIND", data }));
    expect(exportCfg().title).toBe("WITH KIND");
    expect($("host-note").textContent).toBe("Chart loaded from a shared link.");
  }, 60_000);

  it("is refused in words when it holds no chart, and the pane is left as it was", async () => {
    await reopen(enc({ title: "NO KIND AND NO DATA" }));
    expect($("host-note").textContent).toMatch(/That link does not hold a chart/);
    expect(exportCfg().title).not.toBe("NO KIND AND NO DATA");
  }, 60_000);
});

describe("Import style on a chart config with no kind", () => {
  it("says it is a chart config", async () => {
    installHost([makeSlide("s1")]);
    await bootPane();
    ($("json-io") as HTMLTextAreaElement).value = JSON.stringify({ title: "T", data });
    $("style-import").click();
    await sleep(150);
    expect($("host-note").textContent).toBe("Style import failed: that is a chart config — use Import instead");
    expect(localStorage.getItem("ssf-charts-style")).toBeNull();
  });
});
