// @vitest-environment jsdom
import { afterEach, describe, expect, it, vi } from "vitest";
import { buildTableScene } from "../src/core/elements";
import { insertSceneIntoSlide } from "../src/render/powerpoint";
import { _setBatchTimeoutForTest } from "../src/render/host-timing";
import { faults, installHost, makeSlide } from "./helpers/office-host";

/**
 * A table insert on PowerPoint for the web failed with "Failed: PowerPoint did not respond while drawing shapes 1-10 of 23 (45s)
 * PowerPoint stopped answering. If it shows ..." (driven live, 2026-12-23): no full stop between the two sentences, and not a word of
 * whether anything was left on the slide (nothing was). The sentences are joined with their stop, and a sweep that found nothing of the
 * failed draw on a listing proven whole says so, in the words of its "may remain" sentences.
 */
afterEach(() => {
  faults.stallNextDrawBatch = false;
  faults.rollsBackOnStall = false;
  _setBatchTimeoutForTest(45_000);
  vi.unstubAllGlobals();
});

async function failedTableInsert(): Promise<{ message: string; shapes: number }> {
  const slide = makeSlide("s1");
  installHost([slide], [], slide, () => true);
  const scene = buildTableScene(
    [
      ["", "Q1", "Q2"],
      ["Nord", "1", "2"],
    ],
    480,
    {},
  );
  faults.stallNextDrawBatch = true;
  faults.rollsBackOnStall = true;
  _setBatchTimeoutForTest(15);
  let message = "";
  try {
    await insertSceneIntoSlide(scene, { left: 120, top: 160 });
  } catch (err) {
    message = (err as Error).message;
  }
  await new Promise((r) => setTimeout(r, 300));
  return { message, shapes: slide.created.filter((s) => !s.deleted).length };
}

describe("the note of an element insert that PowerPoint stopped answering on", () => {
  it("has a full stop between the timeout and what helps", async () => {
    const { message } = await failedTableInsert();
    expect(message).toMatch(/did not respond while drawing shapes/);
    expect(message).toMatch(/\)\. (?:[^.]*\. )?PowerPoint stopped answering\. If it shows an error/);
  });

  it("says that nothing of the failed draw was left on the slide", async () => {
    const { message, shapes } = await failedTableInsert();
    expect(shapes, "the slide holds shapes of the failed draw, so the claim would be false").toBe(0);
    expect(message).toContain("No shape from the failed draw remains on the slide.");
  });
});
