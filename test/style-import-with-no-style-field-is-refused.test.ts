// @vitest-environment jsdom
import { describe, expect, it } from "vitest";
import { installHost, makeSlide } from "./helpers/office-host";
import { $, bootPane, sleep } from "./helpers/pane-boot";

/**
 * A style file with nothing the charts can use in it is not "Style imported".
 *
 * `{}`, or a file whose every key is not one of the ten style fields, dropped nothing (the unknown keys are never
 * counted as dropped) and kept nothing, and was still stored and reported as imported: an empty style that replaced the
 * one in the browser, under a green note.
 */
const importStyle = async (text: string) => {
  ($("json-io") as HTMLTextAreaElement).value = text;
  $("style-import").click();
  await sleep(150);
};
const stored = () => JSON.parse(localStorage.getItem("ssf-charts-style") ?? "null");
const note = () => $("host-note").textContent ?? "";

describe("style import with no style field in the file", () => {
  it.each([["{}"], ['{"colours":["#1c5cab"]}'], ['{"junk":1,"other":"x"}']])(
    "%s is refused and says there is no style field, and stores nothing",
    async (text) => {
      installHost([makeSlide("s1")]);
      await bootPane();
      await importStyle(text);
      expect(note()).toMatch(/^Style import failed: it has no style field in it/);
      expect(note()).not.toMatch(/Style imported/);
      expect($("host-note").className).toMatch(/status-err/);
      expect(stored()).toBeNull();
    },
  );

  it("still imports a file that has one usable field next to unknown keys", async () => {
    installHost([makeSlide("s1")]);
    await bootPane();
    await importStyle('{"fontSize":12,"junk":1}');
    expect(note()).toMatch(/^Style imported/);
    expect(stored()).toEqual({ fontSize: 12 });
  });
});
