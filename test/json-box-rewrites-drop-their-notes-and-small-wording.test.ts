// @vitest-environment jsdom
import { readFileSync } from "node:fs";
import { afterAll, describe, expect, it, vi } from "vitest";
import { $, bootPane, sleep } from "./helpers/pane-boot";
import { installHost, makeSlide } from "./helpers/office-host";

afterAll(async () => {
  await sleep(250);
});
const note = () => $("host-note").textContent ?? "";
const box = () => $<HTMLTextAreaElement>("json-io");
const STYLE_EXPORTED = "Style exported — share the JSON as your corporate style file.";

describe("Export style over the JSON box", () => {
  it("says the person's own text was replaced, in the same note as the success sentence", async () => {
    installHost([makeSlide("s1")]);
    await bootPane();
    box().value = "[{ my batch }]";
    $("style-export").click();
    expect(note()).toBe(`${STYLE_EXPORTED} It replaced what was in the JSON box.`);
    // The pane's own export is not the person's text: a second press says nothing of replacing.
    $("style-export").click();
    expect(note()).toBe(STYLE_EXPORTED);
  });

  it("CONTROL: an empty box is replaced without a word", async () => {
    installHost([makeSlide("s1")]);
    await bootPane();
    $("style-export").click();
    expect(note()).toBe(STYLE_EXPORTED);
  });

  it("a later Export chart takes the style note away, because the box now holds the chart", async () => {
    installHost([makeSlide("s1")]);
    await bootPane();
    $("style-export").click();
    expect(note()).toBe(STYLE_EXPORTED);
    $("json-export").click();
    expect(note()).toBe("");
    expect(box().value).toContain('"kind"');
  });

  it("a later Export style takes the link note away", async () => {
    installHost([makeSlide("s1")]);
    await bootPane();
    Object.defineProperty(navigator, "clipboard", {
      configurable: true,
      value: { writeText: () => Promise.reject(new Error("denied")) },
    });
    try {
      $("copy-link").click();
      await sleep(20);
      expect(note()).toContain("selected in the JSON box");
      $("style-export").click();
      expect(note()).toBe(STYLE_EXPORTED);
    } finally {
      // @ts-expect-error remove the stub
      delete navigator.clipboard;
    }
  });
});

describe("Import style and Import chart", () => {
  it("do not rewrite the box, so the note about what it holds stands", async () => {
    installHost([makeSlide("s1")]);
    await bootPane();
    $("style-export").click();
    const before = box().value;
    $("style-import").click();
    await sleep(20);
    expect(box().value).toBe(before);
  });
});

describe("the build line's advice", () => {
  it("is not the web's Ctrl+F5 for every host", async () => {
    vi.stubGlobal("__BUILD_STAMP__", "abc1234");
    vi.stubGlobal(
      "fetch",
      vi.fn(async () => ({ ok: true, json: async () => ({ build: "def5678" }) })),
    );
    document.body.innerHTML = '<p id="build-stamp"></p>';
    vi.resetModules();
    const { wireBuildStamp } = await import("../src/taskpane/build-stamp");
    wireBuildStamp();
    await sleep(20);
    const title = document.getElementById("build-stamp")!.title;
    expect(title).toContain("Close and reopen the SSF Charts pane (on the web, reload the browser tab).");
    expect(title).not.toMatch(/Ctrl\+F5/);
    vi.unstubAllGlobals();
  });
});

describe("one name for the table element", () => {
  it("is the pane's card name in the pane, the manifests and the manual", () => {
    const html = readFileSync("src/taskpane/taskpane.html", "utf8");
    const name = /id="table-name">([^<]+)</.exec(html)![1]!.trim();
    for (const f of ["manifest.xml", "manifest-prod.xml", "manifest-harness.xml"])
      expect(readFileSync(f, "utf8"), f).toContain(`<bt:String id="El.table.Label" DefaultValue="${name}" />`);
    expect(readFileSync("docs/MANUAL.md", "utf8")).toContain(`**${name}**`);
  });
});

describe("a ribbon link to an element card", () => {
  it("puts the keyboard on the card's first enabled control", async () => {
    installHost([makeSlide("s1")]);
    // jsdom has no scrolling; the pane's own scroll is a call to this.
    Element.prototype.scrollIntoView = vi.fn();
    await bootPane(undefined, "?tab=elements&el=table");
    const card = document.getElementById("table-insert")!.closest(".el-card")!;
    expect(card.contains(document.activeElement), String(document.activeElement?.id)).toBe(true);
    expect(card.classList.contains("el-flash")).toBe(true);
  });
});

describe("spelling in the pane's own text", () => {
  it("writes colours, rasterise and the full stop of the paused note as the rest of the pane does", () => {
    const html = readFileSync("src/taskpane/taskpane.html", "utf8");
    expect(html).not.toMatch(/\bcolors\b/);
    expect(html).not.toMatch(/Rasterize/);
    const catalogue = readFileSync("src/taskpane/i18n.ts", "utf8");
    expect(catalogue).not.toMatch(/rasterize the chart/);
    expect(readFileSync("src/taskpane/preview.ts", "utf8")).toContain('Insert or Update draws it."');
  });
});
