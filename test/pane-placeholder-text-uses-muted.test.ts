import { readFileSync } from "fs";
import { describe, expect, it } from "vitest";

// A placeholder is text, and the UA's grey for it is not tied to the pane's checked --muted (both schemes).
describe("taskpane.css placeholders", () => {
  it("paints input and textarea placeholders with --muted", () => {
    const css = readFileSync("src/taskpane/taskpane.css", "utf8");
    expect(css).toMatch(/input::placeholder,\s*textarea::placeholder\s*\{[^}]*color:\s*var\(--muted\)/);
  });
});
