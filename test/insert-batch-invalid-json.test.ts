// @vitest-environment jsdom
import { describe, expect, it } from "vitest";
import { installHost, makeSlide } from "./helpers/office-host";
import { $, bootPane, sleep } from "./helpers/pane-boot";

/**
 * INSERT BATCH WORDS A JSON SYNTAX ERROR LIKE IMPORT DOES.
 *
 * The batch handler called `JSON.parse` bare, so the parser's own text ("Expected property name
 * or '}' in JSON at position 1") reached the note with no hint that it was about the JSON box.
 * Import says "Invalid JSON: {error}"; so does this.
 */
describe("Insert batch with text that is not JSON", () => {
  it("says 'Invalid JSON: ...' in the error colour and inserts nothing", async () => {
    const slide = makeSlide("s1");
    installHost([slide]);
    await bootPane();
    ($("json-io") as HTMLTextAreaElement).value = "{";
    $("json-insert-batch").click();
    await sleep(400);
    expect($("host-note").textContent).toMatch(/^Invalid JSON: \S/);
    expect($("host-note").className).toContain("status-err");
    expect(slide.created.filter((s: { deleted?: boolean }) => !s.deleted)).toHaveLength(0);
  });
});
