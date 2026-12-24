// @vitest-environment jsdom
import { describe, expect, it } from "vitest";
import { installHost, makeSlide } from "./helpers/office-host";
import { $, bootPane, importText } from "./helpers/pane-boot";

// JSON that parses but is no chart must be refused in plain words: the note never shows a raw JavaScript
// exception ("Cannot read properties of undefined (reading '0')"), whatever shape the config has.
const RAW =
  /cannot read|is not a function|is not iterable|undefined|null\b|TypeError|RangeError|is not defined|\bNaN\b/i;
const base = { kind: "stacked", width: 600, height: 400 };
const data = (series: unknown, categories: unknown = ["a", "b"]) => ({ ...base, data: { categories, series } });
const shapes: Record<string, unknown> = {
  "series without values": data([{ name: "s" }]),
  "values a string": data([{ name: "s", values: "abc" }]),
  "values a number": data([{ name: "s", values: 5 }]),
  "values null": data([{ name: "s", values: null }]),
  "values an object": data([{ name: "s", values: { 0: 1 } }]),
  "values nested lists": data([{ name: "s", values: [[1], [2]] }]),
  "values of objects": data([{ name: "s", values: [{}, "x"] }]),
  "name an object": data([{ name: {}, values: [1, 2] }]),
  "name a number": data([{ name: 7, values: [1, 2] }]),
  "name null": data([{ name: null, values: [1, 2] }]),
  "name a list": data([{ name: ["a"], values: [1, 2] }]),
  "series entry a list": data([[1, 2]]),
  "series entry null": data([null]),
  "series entry a number": data([5]),
  "series entry a string": data(["s"]),
  "series a string": data("s"),
  "series an object": data({ name: "s", values: [1] }),
  "series null": data(null),
  "categories a string": data([{ name: "s", values: [1] }], "ab"),
  "categories an object": data([{ name: "s", values: [1] }], {}),
  "categories null": data([{ name: "s", values: [1] }], null),
  "categories of objects": data([{ name: "s", values: [1, 2] }], [{}, []]),
  "categories of null": data([{ name: "s", values: [1, 2] }], [null, null]),
  "data a list": { ...base, data: [] },
  "data a string": { ...base, data: "x" },
  "data null": { ...base, data: null },
  "data missing": base,
  "colors a string": data([{ name: "s", values: [1, 2], colors: "red" }]),
  "colors a number": data([{ name: "s", values: [1, 2], colors: 5 }]),
  "color a number": data([{ name: "s", values: [1, 2], color: 5 }]),
  "color an object": data([{ name: "s", values: [1, 2], color: {} }]),
  "decorations a string": { ...data([{ name: "s", values: [1, 2] }]), decorations: "x" },
  "decorations a list": { ...data([{ name: "s", values: [1, 2] }]), decorations: [1] },
  "decorations null": { ...data([{ name: "s", values: [1, 2] }]), decorations: null },
  "style a string": { ...data([{ name: "s", values: [1, 2] }]), style: "x" },
  "style a list": { ...data([{ name: "s", values: [1, 2] }]), style: [] },
  "style palette null": { ...data([{ name: "s", values: [1, 2] }]), style: { palette: null } },
  "style palette a string": { ...data([{ name: "s", values: [1, 2] }]), style: { palette: "Blues" } },
  "waterfall totals a string": {
    ...data([{ name: "s", values: [1, 2] }]),
    kind: "waterfall",
    waterfall: { totalIndices: "1" },
  },
  "waterfall a number": { ...data([{ name: "s", values: [1, 2] }]), kind: "waterfall", waterfall: 5 },
  "numberFormat a string": { ...data([{ name: "s", values: [1, 2] }]), numberFormat: "x" },
  "scale a string": { ...data([{ name: "s", values: [1, 2] }]), scale: "x" },
  "axisBreak a number": { ...data([{ name: "s", values: [1, 2] }]), axisBreak: 5 },
  "title an object": { ...data([{ name: "s", values: [1, 2] }]), title: {} },
  "width a string": { ...data([{ name: "s", values: [1, 2] }]), width: "wide" },
  "kind a number": { ...data([{ name: "s", values: [1, 2] }]), kind: 5 },
  "kind missing": { data: { categories: ["a"], series: [{ name: "s", values: [1] }] } },
  "a number": 5,
  "a string": "x",
  null: null,
  "an empty object": {},
  "a list of numbers": [1, 2],
  "a list with a bad chart": [data([{ name: "s" }])],
};

describe("a config that is valid JSON but no chart", () => {
  it(`${Object.keys(shapes).length} malformed shapes never put raw exception text in the note`, async () => {
    installHost([makeSlide("s1")]);
    await bootPane();
    const leaks: string[] = [];
    for (const [name, shape] of Object.entries(shapes)) {
      await importText(JSON.stringify(shape));
      const text = $("host-note").textContent ?? "";
      if (RAW.test(text.replace(/valid JSON, but not a chart[^.]*\./i, ""))) leaks.push(`${name}: ${text}`);
    }
    expect(leaks).toEqual([]);
  }, 60_000);

  it("a series with no values is refused in plain words", async () => {
    installHost([makeSlide("s1")]);
    await bootPane();
    await importText(JSON.stringify(data([{ name: "s" }])));
    expect($("host-note").textContent).toMatch(/series.*list of values/);
  });
});

describe("an exported style pasted where a chart goes", () => {
  it("points to Import style, and leaves other objects with the plain refusal", async () => {
    installHost([makeSlide("s1")]);
    await bootPane();
    await importText(JSON.stringify({ palette: ["#1c5cab", "#e07b00"], fontSize: 12 }));
    expect($("host-note").textContent).toBe("That is a style, not a chart — use Import style instead.");
    await importText(JSON.stringify({ title: "no data and no style keys" }));
    expect($("host-note").textContent).toMatch(/valid JSON, but not a chart: a chart is an object/);
  });
});
