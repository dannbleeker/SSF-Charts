// @vitest-environment jsdom
import { afterAll, afterEach, describe, expect, it, vi } from "vitest";
import { readFileSync } from "node:fs";
import { bootPane, sleep, exportCfg } from "./helpers/pane-boot";
import { installHost, makeSlide } from "./helpers/office-host";

/**
 * What the pane reads back from storage, and from a shared link, is held to what an import is held to. An older build
 * stored a style unchecked, and a link is typed by anyone: a 200,000-colour palette or a size of 1e9 must not reach
 * every chart's config and its tag, and a link that is no chart must say so instead of being applied half-way.
 */
afterAll(async () => {
  await sleep(250);
});
afterEach(() => {
  window.localStorage.clear();
  window.location.hash = "";
  vi.resetModules();
});

async function reopen(setup: () => void) {
  installHost([makeSlide("s1")]);
  await bootPane();
  setup();
  const parsed = new DOMParser().parseFromString(readFileSync("src/taskpane/taskpane.html", "utf8"), "text/html");
  parsed.querySelectorAll("script").forEach((s) => s.remove());
  document.body.innerHTML = parsed.body.innerHTML;
  vi.resetModules();
  const app = await import("../src/taskpane/app");
  await app.harnessReady;
  await sleep(50);
}

const enc = (o: unknown) => btoa(encodeURIComponent(JSON.stringify(o)));
const colours = (n: number) => Array.from({ length: n }, (_, i) => "#" + (i % 0xffffff).toString(16).padStart(6, "0"));

describe("a stored style is held to the field checks of an import", () => {
  it("caps a stored palette, drops a size of 1e9 and a colour that is not one, and keeps what is usable", async () => {
    await reopen(() =>
      window.localStorage.setItem(
        "ssf-charts-style",
        JSON.stringify({ palette: colours(200_000), fontSize: 1e9, text: "notacolor", fontFamily: "Georgia" }),
      ),
    );
    const { styleSources, currentConfig } = await import("../src/taskpane/pane-state");
    expect(styleSources.file.palette?.length).toBe(64);
    expect(styleSources.file.fontSize).toBeUndefined();
    expect((styleSources.file as Record<string, unknown>).text).toBeUndefined();
    expect(styleSources.file.fontFamily).toBe("Georgia");
    expect((currentConfig().style?.palette as string[] | undefined)?.length ?? 0).toBeLessThanOrEqual(64);
    expect(JSON.stringify(currentConfig()).length).toBeLessThan(20_000);
  }, 60000);

  it("leaves a valid stored style as it was", async () => {
    const style = { palette: ["#1c5cab", "#7fb2e5"], fontSize: 12 };
    await reopen(() => window.localStorage.setItem("ssf-charts-style", JSON.stringify(style)));
    const { styleSources } = await import("../src/taskpane/pane-state");
    expect(styleSources.file).toEqual(style);
  }, 60000);
});

describe("a shared chart link is held to the shape check of the JSON box", () => {
  it("refuses a link that is no chart, in words, and leaves the pane as it was", async () => {
    await reopen(() => {
      window.location.hash = "#c=" + enc({ kind: "stacked", title: "FROM A BAD LINK" });
    });
    await sleep(50);
    expect(document.body.textContent).toMatch(/not a chart/);
    expect(exportCfg().title).not.toBe("FROM A BAD LINK");
  }, 60000);

  it("still opens a valid link", async () => {
    await reopen(() => {
      window.location.hash =
        "#c=" +
        enc({
          kind: "stacked",
          title: "FROM A GOOD LINK",
          data: { categories: ["A", "B"], series: [{ name: "S", values: [3, 4] }] },
        });
    });
    expect(exportCfg().title).toBe("FROM A GOOD LINK");
  }, 60000);
});
