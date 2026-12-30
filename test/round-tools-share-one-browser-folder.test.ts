/** Every round tool drives the browser of the same session folder: playwright-cli keys a session by directory. */
import { readFileSync, readdirSync } from "node:fs";
import { describe, expect, it } from "vitest";

describe("the scripts that open the round browser", () => {
  it("name the session folder, never the directory they were started from", () => {
    const wrong = readdirSync("scripts")
      .filter((f) => f.endsWith(".mjs"))
      .filter((f) => /\bcli\(\s*\w+,\s*process\.cwd\(\)/.test(readFileSync(`scripts/${f}`, "utf8")));
    expect(wrong).toEqual([]);
  });
});
