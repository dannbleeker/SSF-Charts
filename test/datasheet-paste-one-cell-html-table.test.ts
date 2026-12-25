// @vitest-environment jsdom
import { describe, expect, it } from "vitest";
import { mountDatasheet } from "../src/taskpane/datasheet";

// A clipboard with only text/html and a ONE-cell table left the paste to the browser, whose text/plain is empty: nothing went in.
function paste(html: string) {
  const host = document.createElement("div");
  document.body.appendChild(host);
  mountDatasheet(
    host,
    {
      cells: [
        ["", "A"],
        ["S1", "1"],
      ],
    },
    () => {},
  );
  const input = host.querySelector<HTMLInputElement>('input[data-row="1"][data-col="1"]')!;
  const e = new Event("paste", { cancelable: true, bubbles: true }) as ClipboardEvent;
  Object.defineProperty(e, "clipboardData", { value: { getData: (t: string) => (t === "text/html" ? html : "") } });
  input.select(); // the caret, as a person who clicked in the cell has it
  input.dispatchEvent(e);
  const now = host.querySelector<HTMLInputElement>('input[data-row="1"][data-col="1"]')!;
  return { value: now.value, prevented: e.defaultPrevented };
}

describe("a one-cell HTML table", () => {
  it("goes into the cell", () => {
    expect(paste("<table><tr><td>42</td></tr></table>")).toEqual({ value: "42", prevented: true });
  });
  it("a plain one-cell paste is still the browser's own", () => {
    const host = document.createElement("div");
    document.body.appendChild(host);
    mountDatasheet(
      host,
      {
        cells: [
          ["", "A"],
          ["S1", "1"],
        ],
      },
      () => {},
    );
    const e = new Event("paste", { cancelable: true, bubbles: true }) as ClipboardEvent;
    Object.defineProperty(e, "clipboardData", { value: { getData: (t: string) => (t === "text/plain" ? "42" : "") } });
    host.querySelector('input[data-row="1"][data-col="1"]')!.dispatchEvent(e);
    expect(e.defaultPrevented).toBe(false);
  });
});
