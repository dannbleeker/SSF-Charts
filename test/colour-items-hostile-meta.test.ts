// @vitest-environment jsdom
/**
 * A colour picker writes into an imported series' `colors` only if that is a list.
 *
 * `cellColours` read `meta.colors ?? []`, so a hostile or hand-edited import with a STRING there
 * (`seriesMeta[].colors: "#aabbcc"`) was indexed character by character and written back as
 * one-character colour cells. A value that is not a list is now taken as no colours at all.
 */
import { describe, expect, it } from "vitest";
import { installHost, makeSlide } from "./helpers/office-host";
import { bootPane } from "./helpers/pane-boot";
import { sampleConfig } from "../src/core/samples";
import { $, sleep } from "./helpers/pane-boot";

describe("colourItems with a seriesMeta colors that is no list", () => {
  it.each(["violin", "boxplot"] as const)(
    "%s: a string is replaced by cells that are null or the picked colour",
    async (kind) => {
      installHost([makeSlide("s1")]);
      await bootPane();
      ($("json-io") as HTMLTextAreaElement).value = JSON.stringify(sampleConfig(kind));
      $("json-import").click();
      await sleep(40);
      const { state } = await import("../src/taskpane/pane-state");
      const { colourItems } = await import("../src/taskpane/colour-items");
      state.seriesMeta[0] = { ...(state.seriesMeta[0] ?? {}), colors: "#aabbcc" as unknown as (string | null)[] };
      const items = colourItems();
      expect(items.length, "set-up: no pickers listed").toBeGreaterThan(1);
      items[1].set("#123456");
      const written = state.seriesMeta.flatMap((m) => (m?.colors ? [m.colors] : []));
      const cells = written.flat();
      expect(written.every(Array.isArray), "colors is not a list").toBe(true);
      expect(cells.filter((c) => c !== null)).toEqual(["#123456"]);
    },
  );
});
