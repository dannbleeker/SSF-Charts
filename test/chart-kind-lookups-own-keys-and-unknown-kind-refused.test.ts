// @vitest-environment jsdom
import { afterAll, afterEach, describe, expect, it, vi } from "vitest";
import { bootPane, sleep, importConfig, importText, $ } from "./helpers/pane-boot";
import { installHost, makeSlide } from "./helpers/office-host";
import { estimateNodeCount } from "../src/core/node-estimate";
import { buildStoredScene, PREBUILD_ESTIMATE } from "../src/render/scene-limit";
import { CHART_KINDS, sampleConfig } from "../src/core/samples";
import type { ChartConfig } from "../src/core/types";

/**
 * A table keyed by chart kind is read with OWN keys only. `"constructor" in PER_CELL` and `PREBUILD_SLACK["constructor"]`
 * found Object.prototype's members, so the estimate was NaN and a small chart was refused as "too large to draw: more
 * than 131,072 shapes". And a kind the engine does not know is refused where a config comes in, because the engine draws
 * it as a default column chart and the tag would say something else.
 */
afterAll(async () => {
  await sleep(250);
});
afterEach(() => {
  window.localStorage.clear();
  window.location.hash = "";
  vi.resetModules();
});

const small = (kind: string): ChartConfig =>
  ({
    kind,
    width: 600,
    height: 400,
    data: { categories: ["A", "B"], series: [{ name: "S", values: [3, 4] }] },
  }) as unknown as ChartConfig;

describe("kind-keyed tables are read with own keys", () => {
  for (const kind of ["constructor", "__proto__", "toString", "hasOwnProperty", "valueOf"]) {
    it(`kind "${kind}" is estimated like the default kind, a finite count`, () => {
      const want = estimateNodeCount(small("stacked"));
      expect(estimateNodeCount(small(kind))).toBe(want);
      expect(Number.isFinite(PREBUILD_ESTIMATE(small(kind)))).toBe(true);
      expect(PREBUILD_ESTIMATE(small(kind))).toBeLessThan(131072);
    });
    it(`kind "${kind}" is not refused as too large to build`, () => {
      expect(() => buildStoredScene(small(kind))).not.toThrow();
    });
  }
});

describe("a config whose kind the engine does not know is refused where it comes in", () => {
  it("the JSON box says so and applies nothing", async () => {
    installHost([makeSlide("s1")]);
    await bootPane();
    for (const kind of ["notakind", "constructor", "__proto__"]) {
      await importConfig(small(kind));
      const note = $("host-note").textContent ?? "";
      expect(note).toContain(`"${kind}" is not a chart type SSF Charts knows.`);
    }
  }, 60000);

  it("names a kind of 1e999 as Infinity, not null", async () => {
    installHost([makeSlide("s1")]);
    await bootPane();
    await importText('{"kind":1e999,"data":{"categories":["A"],"series":[{"name":"S","values":[1]}]}}');
    expect($("host-note").textContent).toBe('The chart type ("kind") must be text, such as "stacked", not Infinity.');
  }, 60000);

  it("a kind that is not a text says it must be a text, and shows what it was", async () => {
    installHost([makeSlide("s1")]);
    await bootPane();
    for (const [kind, shown] of [
      [{ a: 1 }, '{"a":1}'],
      [["column"], '["column"]'],
      [5, "5"],
    ] as const) {
      await importConfig(small(kind as never));
      const note = $("host-note").textContent ?? "";
      expect(note).toBe(`The chart type ("kind") must be text, such as "stacked", not ${shown}.`);
      expect(note).not.toContain("[object Object]");
    }
  }, 60000);

  it("cuts a long kind name without splitting a surrogate pair", async () => {
    installHost([makeSlide("s1")]);
    await bootPane();
    // The pair sits across the 40-character cut.
    for (const kind of ["k".repeat(39) + "\u{1F600}" + "z".repeat(20), "k".repeat(38) + "\u{1F600}" + "z".repeat(20)]) {
      await importConfig(small(kind));
      const note = $("host-note").textContent ?? "";
      expect(note).toContain("is not a chart type SSF Charts knows.");
      expect(note, "a lone half of a pair").not.toMatch(/[\ud800-\udbff](?![\udc00-\udfff])/);
    }
  }, 60000);

  it("a config with no kind is shown, offered options and exported as the type it is drawn as", async () => {
    installHost([makeSlide("s1")]);
    await bootPane();
    const noKind = { width: 600, height: 400, data: { categories: ["A"], series: [{ name: "S", values: [3] }] } };
    await importConfig(noKind as never);
    expect($("type-sub").textContent, "the Chart type summary is blank").toBe("Stacked");
    const active = [...document.querySelectorAll<HTMLElement>(".thumb.active")].map((b) => b.dataset.kind);
    expect(active, "no tile marks the type").toEqual(["stacked"]);
    const { currentConfig } = await import("../src/taskpane/pane-state");
    expect(JSON.parse(JSON.stringify(currentConfig())).kind).toBe("stacked");
    (document.querySelector('.thumb[data-kind="clustered"]') as HTMLElement).click();
    expect($("type-sub").textContent).toBe("Clustered");
    expect(JSON.parse(JSON.stringify(currentConfig())).kind).toBe("clustered");
  }, 60000);

  it("every kind of the gallery, and a config with no kind, still pass", async () => {
    installHost([makeSlide("s1")]);
    await bootPane();
    const { refusedShape } = await import("../src/taskpane/export-io");
    for (const { kind } of CHART_KINDS) {
      const cfg = sampleConfig(kind);
      expect(refusedShape(cfg, cfg), kind).toBe(false);
    }
    const noKind = { data: { categories: ["a"], series: [{ name: "s", values: [1] }] } };
    expect(refusedShape(noKind, noKind)).toBe(false);
    const bad = small("notakind");
    expect(refusedShape(bad, bad)).toBe(true);
    expect(refusedShape(bad, bad, true)).toBe(true);
  }, 60000);
});
