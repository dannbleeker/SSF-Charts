// @vitest-environment jsdom
import { afterEach, describe, expect, it, vi } from "vitest";
import { sampleConfig } from "../src/core/samples";
import { installHost, makeSlide } from "./helpers/office-host";
import { $, bootPane, sleep } from "./helpers/pane-boot";

/**
 * A STOPPED INSERT BATCH SAYS HOW FAR IT GOT.
 *
 * The note said only "Stopped — anything already drawn was kept", over a deck that now held some of the charts and not the rest.
 * It says "1 of 3 charts went in." with the Stop, whether the Stop came between two charts or in the middle of one.
 */
const run = { mode: "between" as "between" | "inside", calls: 0 };
vi.mock("../src/render/powerpoint", async (importOriginal) => {
  const real = await importOriginal<typeof import("../src/render/powerpoint")>();
  const { asStopped } = await import("../src/render/run-stop");
  return {
    ...real,
    insertSceneIntoSlide: async (...a: Parameters<typeof real.insertSceneIntoSlide>) => {
      run.calls++;
      if (run.calls === 2 && run.mode === "inside") {
        real.requestStop();
        throw asStopped(new Error("Stopped."));
      }
      const r = await real.insertSceneIntoSlide(...a);
      if (run.calls === 1 && run.mode === "between") real.requestStop();
      return r;
    },
  };
});
afterEach(() => {
  run.calls = 0;
});

async function stoppedBatch(mode: "between" | "inside"): Promise<string> {
  run.mode = mode;
  installHost([makeSlide("s1")]);
  await bootPane();
  ($("json-io") as HTMLTextAreaElement).value = JSON.stringify([
    sampleConfig("clustered"),
    sampleConfig("stacked"),
    sampleConfig("clustered"),
  ]);
  $("json-insert-batch").click();
  await sleep(4000);
  return $("host-note").textContent ?? "";
}

describe("an Insert batch that was stopped", () => {
  it("between two charts says 1 of 3 charts went in", async () => {
    expect(await stoppedBatch("between")).toMatch(/1 of 3 charts went in\..*Stopped/);
  }, 30000);
  it("in the middle of a chart says 1 of 3 charts went in", async () => {
    expect(await stoppedBatch("inside")).toMatch(/1 of 3 charts went in\..*Stopped/);
  }, 30000);
});
