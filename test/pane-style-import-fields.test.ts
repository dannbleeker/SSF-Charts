// @vitest-environment jsdom
import { describe, expect, it } from "vitest";
import { installHost, makeSlide } from "./helpers/office-host";
import { $, bootPane, importText, sleep } from "./helpers/pane-boot";

const importStyle = async (text: string) => {
  ($("json-io") as HTMLTextAreaElement).value = text;
  $("style-import").click();
  await sleep(150);
};
const stored = () => JSON.parse(localStorage.getItem("ssf-charts-style") ?? "null");
const note = () => $("host-note").textContent ?? "";

describe("style import checks each field", () => {
  it.each([
    ['{"palette":[1,2]}'],
    ['{"palette":["notacolor"]}'],
    ['{"palette":[]}'],
    ['{"fontSize":"big"}'],
    ['{"fontSize":1e9}'],
    ['{"fontSize":0}'],
    ['{"fontSize":-3}'],
    ['{"fontFamily":5}'],
    ['{"negative":5,"neutral":"nope"}'],
    ['{"background":null}'],
  ])("%s is refused, not stored, and does not say 'Style imported'", async (text) => {
    installHost([makeSlide("s1")]);
    await bootPane();
    await importStyle(text);
    expect(note()).toMatch(/^Style import failed: /);
    expect(note()).not.toMatch(/Style imported/);
    expect($("host-note").className).toMatch(/status-err/);
    expect(stored()).toBeNull();
  });

  it("keeps the good fields of a mixed style and names the ones it left out", async () => {
    installHost([makeSlide("s1")]);
    await bootPane();
    await importStyle('{"palette":["#1c5cab","notacolor"],"fontSize":12,"negative":"red","fontFamily":"Calibri"}');
    expect(note()).toMatch(/^Style imported/);
    expect(note()).toMatch(/palette/);
    expect(note()).not.toMatch(/fontSize|negative|fontFamily/);
    expect(stored()).toEqual({ fontSize: 12, negative: "red", fontFamily: "Calibri" });
  });

  it("says both when a field was left out and the palette was cut", async () => {
    installHost([makeSlide("s1")]);
    await bootPane();
    const palette = Array.from({ length: 70 }, (_, i) => `#${(i + 16).toString(16).padStart(2, "0")}5ca0`);
    await importStyle(JSON.stringify({ palette, negative: "notacolor", fontSize: 12 }));
    expect(note()).toMatch(/^Style imported without negative/);
    expect(note(), "the palette cut went unsaid").toMatch(/palette of 70 colours was cut to the first 64/);
  });

  it("says when the file asks for a font charts do not use, and stays quiet for the font they have", async () => {
    installHost([makeSlide("s1")]);
    await bootPane();
    await importStyle('{"palette":["#1c5cab"],"fontFamily":"Calibri"}');
    expect(note()).toBe(
      "Style imported — applied to every chart from this pane. Its font, Calibri, was not used: charts keep Segoe UI, because they are measured with it.",
    );
    expect(stored()).toEqual({ palette: ["#1c5cab"], fontFamily: "Calibri" });
    await importStyle(JSON.stringify({ palette: ["#1c5cab"], fontFamily: '"Segoe UI", Arial, sans-serif' }));
    expect(note()).toBe("Style imported — applied to every chart from this pane.");
  });

  it("accepts every colour spelling the chart draws, and says nothing was left out", async () => {
    installHost([makeSlide("s1")]);
    await bootPane();
    const style = {
      palette: ["#1c5cab", "#abc", "red", "rgb(10, 20, 200)", "hsl(210, 50%, 40%)"],
      background: "transparent",
      fontSize: 14,
      neutral: "#888",
    };
    await importStyle(JSON.stringify(style));
    expect(note()).toBe("Style imported — applied to every chart from this pane.");
    expect(stored()).toEqual(style);
  });

  it("still refuses what it refused before", async () => {
    installHost([makeSlide("s1")]);
    await bootPane();
    await importStyle("[]");
    expect(note()).toMatch(/list of charts/);
    await importStyle('{"palette":null}');
    expect(note()).toMatch(/null/);
    await importText("{}");
  });
});
