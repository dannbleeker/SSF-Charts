// @vitest-environment jsdom
import { expect, it, vi } from "vitest";
import { sampleConfig } from "../src/core/samples";
import { batchClauses, insertChartBatch } from "../src/taskpane/batch-insert";
import { installHost, makeSlide } from "./helpers/office-host";
import { bootPane } from "./helpers/pane-boot";

/** A chart the host refused in a batch left the slide added for it, empty, and asked the person to delete it. */
vi.mock("../src/render/powerpoint", async (importOriginal) => ({
  ...(await importOriginal<typeof import("../src/render/powerpoint")>()),
  insertSceneIntoSlide: async () => {
    throw new Error("host refused a queued command");
  },
}));

it("a chart skipped in a batch takes its empty slide with it, and the note asks for nothing", async () => {
  const slides = [makeSlide("s1")];
  installHost(slides);
  await bootPane();
  const out = await insertChartBatch([sampleConfig("clustered") as never, sampleConfig("line") as never]);
  expect(out.skipped).toHaveLength(2);
  expect(out.stranded).toBe(0);
  expect(slides.filter((s) => !(s as { deleted?: boolean }).deleted)).toHaveLength(1);
  expect(batchClauses(out, 2).setback).not.toMatch(/may be empty or half-drawn/);
}, 30000);
