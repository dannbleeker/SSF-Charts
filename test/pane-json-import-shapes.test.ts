// @vitest-environment jsdom
import { describe, expect, it } from "vitest";
import { installHost, makeSlide } from "./helpers/office-host";
import { sampleConfig } from "../src/core/samples";
import { $, bootPane, exportCfg, importConfig, importText } from "./helpers/pane-boot";

const RAW_JS = /Cannot read|is not a function|is not iterable|undefined|\[object|NaN|not defined/;
const base: any = sampleConfig("clustered");

describe("JSON import of something that is not a chart", () => {
  const cases: [string, unknown][] = [
    ["null", null],
    ["a number", 5],
    ["a string", "x"],
    ["{}", {}],
    ["[]", []],
    ["[5]", [5]],
    ["data: null", { ...base, data: null }],
    ["categories: 5", { ...base, data: { ...base.data, categories: 5 } }],
    ["series: 'x'", { ...base, data: { ...base.data, series: "x" } }],
    ["series: [null]", { ...base, data: { ...base.data, series: [null] } }],
  ];
  it.each(cases)("%s gets a plain refusal and leaves the pane as it was", async (_name, value) => {
    installHost([makeSlide("s1")]);
    await bootPane();
    const before = JSON.stringify(exportCfg());
    await importConfig(value);
    const note = $("host-note").textContent ?? "";
    expect(note, "note").toMatch(/valid JSON|no charts/);
    expect(note, "raw JavaScript exception text in the note").not.toMatch(RAW_JS);
    expect($("host-note").className).toMatch(/status-err/);
    expect(JSON.stringify(exportCfg())).toBe(before);
  });
});

describe("JSON import of a chart whose text fields are not text", () => {
  it("shows no [object Object] for a series name, a category, the title or a scale limit", async () => {
    installHost([makeSlide("s1")]);
    await bootPane();
    await importText(
      JSON.stringify({
        ...base,
        title: { a: 1 },
        footnote: { b: 1 },
        valueAxisTitle: [1],
        scale: { min: "a", max: {} },
        data: {
          ...base.data,
          categories: [{}, null, 5, "x"],
          series: [{ name: {}, values: [1, 2, 3, 4] }, ...base.data.series.slice(1)],
        },
      }),
    );
    expect($("host-note").textContent).toBe("Chart config loaded.");
    const shown = [
      ...[...document.querySelectorAll<HTMLInputElement>("#datasheet input, #options input, #chart-title")].map(
        (i) => i.value,
      ),
      ...[...document.querySelectorAll<HTMLElement>("#options .series-colors label")].map((l) => l.textContent ?? ""),
      $("preview").textContent ?? "",
    ].join("|");
    expect(shown).not.toMatch(/\[object|undefined|NaN/);
    const out = exportCfg();
    expect(out.title ?? "").toBe("");
    expect(out.data.series[0].name).toBe("");
  });
});

it("a list of one chart is that chart, and is not told to insert all of them", async () => {
  installHost([makeSlide("s1")]);
  await bootPane();
  await importConfig([sampleConfig("line")]);
  expect($("host-note").textContent).toBe("Chart config loaded.");
  await importConfig([sampleConfig("line"), base]);
  expect($("host-note").textContent).toContain("Loaded chart 1 of 2");
});
