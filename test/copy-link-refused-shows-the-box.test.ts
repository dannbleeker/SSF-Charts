// @vitest-environment jsdom
import { afterAll, describe, expect, it } from "vitest";
import { $, bootPane, sleep } from "./helpers/pane-boot";
import { installHost, makeSlide } from "./helpers/office-host";

afterAll(async () => {
  await sleep(250);
});
const note = () => $("host-note").textContent ?? "";

describe("Copy chart link with the clipboard refused", () => {
  it("takes the person to the JSON box with the link selected", async () => {
    installHost([makeSlide("s1")]);
    await bootPane();
    Object.defineProperty(navigator, "clipboard", {
      configurable: true,
      value: { writeText: () => Promise.reject(new Error("denied")) },
    });
    try {
      $("copy-link").click();
      await sleep(20);
      const box = $<HTMLTextAreaElement>("json-io");
      expect(box.value).toContain("#c=");
      expect($("panel-automation").classList.contains("active")).toBe(true);
      expect(document.activeElement).toBe(box);
      expect(box.selectionStart).toBe(0);
      expect(box.selectionEnd).toBe(box.value.length);
      expect(note()).toContain("selected in the JSON box");
    } finally {
      // @ts-expect-error remove the stub
      delete navigator.clipboard;
    }
  });
});

describe("Copy chart link over text already in the JSON box", () => {
  it("says the link replaced it, and the note goes at the next edit", async () => {
    installHost([makeSlide("s1")]);
    await bootPane();
    Object.defineProperty(navigator, "clipboard", {
      configurable: true,
      value: { writeText: () => Promise.reject(new Error("denied")) },
    });
    try {
      $<HTMLTextAreaElement>("json-io").value = "[{ my batch }]";
      $("copy-link").click();
      await sleep(20);
      expect(note()).toContain("replaced what was in the JSON box");
      $("json-io").dispatchEvent(new Event("input", { bubbles: true }));
      await sleep(20);
      expect(note()).toBe("");
    } finally {
      // @ts-expect-error remove the stub
      delete navigator.clipboard;
    }
  });
});

describe("A byte-order mark in the JSON box", () => {
  it("is dropped before Import, Insert batch and Import style read the box", async () => {
    installHost([makeSlide("s1")]);
    await bootPane();
    const box = $<HTMLTextAreaElement>("json-io");
    box.value = "﻿" + JSON.stringify({ palette: ["#1c5cab"] });
    $("style-import").click();
    await sleep(20);
    expect(note()).not.toContain("Unexpected");
    expect(note()).not.toContain("Invalid JSON");
    box.value =
      "﻿" + JSON.stringify({ kind: "clustered", data: { categories: ["a"], series: [{ name: "s", values: [1] }] } });
    $("json-import").click();
    await sleep(60);
    expect(note()).not.toContain("Invalid JSON");
  });
});

describe("Export after a refused link, and over text in the JSON box", () => {
  it("drops the link note, nags only about the person's own text, and not about an earlier export", async () => {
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
      $("json-export").click();
      expect(note(), "the link is no longer what is in the box").not.toContain("selected in the JSON box");
      expect(note(), "an earlier link of ours is not the person's text").not.toContain("replaced");
      $("json-export").click();
      expect(note(), "a second Export does not nag").not.toContain("replaced");
      $<HTMLTextAreaElement>("json-io").value = "my own notes";
      $("json-export").click();
      expect(note()).toBe("Export current replaced what was in the JSON box.");
    } finally {
      // @ts-expect-error remove the stub
      delete navigator.clipboard;
    }
  });
});

describe("Copy chart link of a chart too large for one", () => {
  it("copies nothing and says what to use instead", async () => {
    installHost([makeSlide("s1")]);
    await bootPane();
    const { state } = await import("../src/taskpane/pane-state");
    let copied = 0;
    Object.defineProperty(navigator, "clipboard", {
      configurable: true,
      value: { writeText: async () => void copied++ },
    });
    state.extras = { ...state.extras, junk: "x".repeat(1_600_000) } as never;
    try {
      $("copy-link").click();
      await sleep(20);
      expect(copied).toBe(0);
      expect(note()).toContain("too large for a link");
    } finally {
      state.extras = {};
      // @ts-expect-error remove the stub
      delete navigator.clipboard;
    }
  });
});
