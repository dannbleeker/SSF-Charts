// @vitest-environment jsdom
import { afterAll, afterEach, describe, expect, it, vi } from "vitest";
import { readFileSync } from "node:fs";
import { bootPane, importConfig, sleep, exportCfg } from "./helpers/pane-boot";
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
  it("caps a stored palette, clamps a size of 1e9, drops a colour that is not one, and keeps what is usable", async () => {
    await reopen(() =>
      window.localStorage.setItem(
        "ssf-charts-style",
        JSON.stringify({ palette: colours(200_000), fontSize: 1e9, text: "notacolor", fontFamily: "Georgia" }),
      ),
    );
    const { styleSources, currentConfig } = await import("../src/taskpane/pane-state");
    expect(styleSources.file.palette?.length).toBe(64);
    expect(styleSources.file.fontSize).toBe(2000);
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

describe("a stored style is repaired the way the engine reads it, not dropped", () => {
  it("keeps the good palette entries and puts the default colour in the bad slot", async () => {
    await reopen(() =>
      window.localStorage.setItem("ssf-charts-style", JSON.stringify({ palette: ["#1c5cab", "notacolor", "#7fb2e5"] })),
    );
    const { styleSources } = await import("../src/taskpane/pane-state");
    const { PALETTE } = await import("../src/core/style");
    expect(styleSources.file.palette).toEqual(["#1c5cab", PALETTE[1], "#7fb2e5"]);
  }, 60000);

  it("clamps a size the engine clamps and drops one it cannot read", async () => {
    await reopen(() => window.localStorage.setItem("ssf-charts-style", JSON.stringify({ fontSize: 500 })));
    const { styleSources } = await import("../src/taskpane/pane-state");
    expect(styleSources.file.fontSize).toBe(500);
    const { repairStoredStyle } = await import("../src/taskpane/style-check");
    expect(repairStoredStyle({ fontSize: 5000 }).fontSize).toBe(2000);
    expect(repairStoredStyle({ fontSize: 0.5 }).fontSize).toBe(2);
    expect("fontSize" in repairStoredStyle({ fontSize: 0 })).toBe(false);
    expect("fontSize" in repairStoredStyle({ fontSize: "big" })).toBe(false);
  }, 60000);

  it("keeps only the ten known style keys, on read-back and on import, and never a prototype key", async () => {
    const { repairStoredStyle, checkStyleFields } = await import("../src/taskpane/style-check");
    const raw = JSON.parse(
      `{"palette":["#112233"],"fontSize":12,"junk":"${"x".repeat(4_000_000)}","__proto__":{"palette":["red"]},"constructor":1}`,
    ) as Record<string, unknown>;
    for (const out of [repairStoredStyle(raw), checkStyleFields(raw).style]) {
      expect(Object.keys(out).sort()).toEqual(["fontSize", "palette"]);
      expect(Object.getPrototypeOf(out)).toBe(Object.prototype);
      expect(JSON.stringify(out).length).toBeLessThan(200);
    }
  }, 60000);

  it("still caps a hostile palette of 200k mixed entries and drops a prototype key", async () => {
    const { repairStoredStyle } = await import("../src/taskpane/style-check");
    const hostile = JSON.parse('{"__proto__":{"polluted":1},"palette":[]}') as Record<string, unknown>;
    hostile.palette = [...colours(100_000), ...Array.from({ length: 100_000 }, () => "nope")];
    const out = repairStoredStyle(hostile);
    expect((out.palette as string[]).length).toBe(64);
    expect(Object.getPrototypeOf(out)).toBe(Object.prototype);
    expect((out as { polluted?: number }).polluted).toBeUndefined();
    expect("palette" in repairStoredStyle({ palette: ["x", 3] })).toBe(false);
  }, 60000);
});

describe("what a shared link has to say survives the boot, however late Office answers", () => {
  const wide = {
    kind: "stacked",
    data: { categories: ["a", "b"], series: [{ name: "s", values: [1, 2, 3, 4] }] },
  };
  it.each([
    ["at once", 0],
    ["after the pane is drawn", 60],
  ])(
    "Office answers %s",
    async (_when, ms) => {
      for (const [cfg, said] of [
        [wide, /./],
        [
          { ...wide, data: { categories: ["a"], series: [{ name: "s", values: [1] }] } },
          /^Chart loaded from a shared link\.$/,
        ],
      ] as const) {
        await reopen(() => {
          window.location.hash = "#c=" + enc(cfg);
          const office = (globalThis as unknown as { Office: { onReady: (f: () => void) => void } }).Office;
          const ready = office.onReady.bind(office);
          if (ms) office.onReady = (f) => void setTimeout(() => ready(f), ms);
        });
        await sleep(ms + 100);
        const note = document.getElementById("host-note")!.textContent!;
        expect(note).toMatch(said);
        if (cfg === wide) expect(note).not.toMatch(/Chart loaded/);
      }
    },
    60000,
  );
});

describe("a shared chart link is held to the shape check of the JSON box", () => {
  it("refuses a link that is no chart, in words, and leaves the pane as it was", async () => {
    await reopen(() => {
      window.location.hash = "#c=" + enc({ kind: "stacked", title: "FROM A BAD LINK" });
    });
    await sleep(50);
    expect(document.body.textContent).toMatch(/That link does not hold a chart/);
    expect(document.body.textContent).not.toMatch(/valid JSON/);
    expect(exportCfg().title).not.toBe("FROM A BAD LINK");
  }, 60000);

  it("opens a link pasted into a tab that already shows the pane, and keeps the chart in it when the link is none", async () => {
    installHost([makeSlide("s1")]);
    await bootPane();
    const mine = { kind: "stacked", title: "MINE", data: { categories: ["A"], series: [{ name: "S", values: [3] }] } };
    await importConfig(mine);
    const paste = async (hash: string) => {
      window.location.hash = hash;
      await sleep(20);
      return document.getElementById("host-note")!.textContent;
    };
    const link = "#c=" + enc({ ...mine, title: "LINKED" });
    expect(await paste(link.slice(0, 40))).toMatch(/That link could not be read/);
    await paste("#c=");
    expect(await paste("#c=" + enc({ kind: "stacked" }))).toMatch(/does not hold a chart/);
    expect(exportCfg().title).toBe("MINE");
    await paste(link);
    expect(exportCfg().title).toBe("LINKED");
    document.dispatchEvent(new KeyboardEvent("keydown", { key: "z", ctrlKey: true, bubbles: true }));
    expect(exportCfg().title).toBe("MINE");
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
