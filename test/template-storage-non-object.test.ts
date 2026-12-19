// @vitest-environment jsdom
import { afterAll, describe, expect, it, vi } from "vitest";
import { readFileSync } from "fs";
import { bootPane, sleep } from "./helpers/pane-boot";
import { installHost, makeSlide } from "./helpers/office-host";

afterAll(async () => {
  await sleep(250);
});

/** Put `stored` under the template key, then open the pane again as a fresh page would. */
async function reopenWith(key: string, stored: string) {
  installHost([makeSlide("s1")]);
  await bootPane();
  window.localStorage.setItem(key, stored);
  const parsed = new DOMParser().parseFromString(readFileSync("src/taskpane/taskpane.html", "utf8"), "text/html");
  parsed.querySelectorAll("script").forEach((s) => s.remove());
  document.body.innerHTML = parsed.body.innerHTML;
  vi.resetModules();
  const app = await import("../src/taskpane/app");
  await app.harnessReady;
  await sleep(20);
}
const userOptions = () =>
  [...document.querySelectorAll<HTMLOptionElement>("#template-list option")]
    .filter((o) => o.value.startsWith("user:"))
    .map((o) => o.value);
const chart = { kind: "stacked", data: { categories: ["a"], series: [{ name: "S", values: [1] }] } };

describe("saved templates must be a table", () => {
  for (const stored of ['"abc"', "[1,2]", "[]", "5", "true", "null"]) {
    it(`storage holding ${stored} is no templates, not one phantom per character or index`, async () => {
      await reopenWith("ssf-charts-templates", stored);
      expect(userOptions()).toEqual([]);
    });
  }

  it("a real table of templates is still read, entries and all", async () => {
    await reopenWith("ssf-charts-templates", JSON.stringify({ good: chart, other: chart }));
    expect(userOptions()).toEqual(["user:good", "user:other"]);
  });

  it("the pre-rename key is read the same way", async () => {
    await reopenWith("powerchart-templates", '"abc"');
    expect(userOptions()).toEqual([]);
  });
});

describe("a saved style must be an object", () => {
  for (const stored of ['"abc"', "[1,2]", "5", "true"]) {
    it(`style storage holding ${stored} leaves the style empty`, async () => {
      await reopenWith("ssf-charts-style", stored);
      const { styleSources } = await import("../src/taskpane/pane-state");
      expect(styleSources.file).toEqual({});
    });
  }
  it("a style object is still read", async () => {
    await reopenWith("ssf-charts-style", JSON.stringify({ palette: ["#1c5cab"] }));
    const { styleSources } = await import("../src/taskpane/pane-state");
    expect(styleSources.file).toEqual({ palette: ["#1c5cab"] });
  });
});
