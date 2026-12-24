// @vitest-environment jsdom
import { readFileSync } from "fs";
import { describe, expect, it } from "vitest";

/**
 * The five Elements cards each had a button named "Insert", so a screen reader's list of buttons read "Insert" five times. The
 * visible word stays first and the card's name follows it (`aria-labelledby`), and no two buttons on a tab share a name.
 */
const html = readFileSync("src/taskpane/taskpane.html", "utf8");

function nameOf(el: Element, doc: Document): string {
  const by = el.getAttribute("aria-labelledby");
  if (by)
    return by
      .split(/\s+/)
      .map((id) => doc.getElementById(id)?.textContent?.trim() ?? "")
      .join(" ");
  return (el.getAttribute("aria-label") ?? el.textContent ?? "").replace(/\s+/g, " ").trim();
}

describe("the pane's buttons", () => {
  const doc = new DOMParser().parseFromString(html, "text/html");
  it("name the Elements cards' Insert buttons by their card, visible word first", () => {
    const names = [...doc.querySelectorAll(".el-insert")].map((b) => nameOf(b, doc));
    expect(names).toEqual([
      "Insert Harvey ball",
      "Insert Checkbox",
      "Insert Process flow",
      "Insert KPI tile",
      "Insert Table from datasheet",
    ]);
  });
  it("share no accessible name within a tab", () => {
    for (const panel of doc.querySelectorAll(".tab-panel")) {
      const names = [...panel.querySelectorAll("button")].map((b) => nameOf(b, doc)).filter(Boolean);
      const twice = names.filter((n, i) => names.indexOf(n) !== i);
      expect(twice, `${panel.id}`).toEqual([]);
    }
  });
});
