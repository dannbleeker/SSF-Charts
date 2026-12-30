// @vitest-environment jsdom
import { expect, it } from "vitest";
import { wireActionsMenu, wireTabs } from "../src/taskpane/pane-chrome";
import { readFileSync } from "fs";

const press = (el: Element, key: string, held: KeyboardEventInit) => {
  const e = new KeyboardEvent("keydown", { key, bubbles: true, cancelable: true, ...held });
  el.dispatchEvent(e);
  return e.defaultPrevented;
};

it("leaves an arrow held with Alt, Ctrl or Meta to the browser, on the tabs and the menu", () => {
  document.body.innerHTML = readFileSync("src/taskpane/taskpane.html", "utf8").replace(
    /[\s\S]*<body[^>]*>|<\/body>[\s\S]*/g,
    "",
  );
  wireTabs();
  wireActionsMenu();
  const tab = document.querySelector('[role="tab"]')!;
  const button = document.querySelector('[aria-haspopup="menu"], [aria-haspopup="true"]')!;
  for (const held of [{ altKey: true }, { ctrlKey: true }, { metaKey: true }]) {
    expect(press(tab, "ArrowLeft", held)).toBe(false);
    expect(press(button, "ArrowDown", held)).toBe(false);
    expect(press(document.querySelector('[role="menu"]')!, "Home", held)).toBe(false);
  }
  expect(press(tab, "ArrowRight", {})).toBe(true);
});
