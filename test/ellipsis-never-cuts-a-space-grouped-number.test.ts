import { describe, expect, it } from "vitest";
import { ellipsize, ellipsizeName, textWidth } from "../src/core/scene";

/**
 * "Omsætning 1 200 000 kr" cut straight after a thousands gap ("Omsætning 1 …", "Omsætning 1 200 …") printed another
 * number, while every width in between gave "Omsætning…". At EVERY width the kept text holds the whole figure or none of it.
 */
const NBSP = " ";
const NNBSP = " ";

/** The text in front of the ellipsis, or the whole text when it was not cut. */
const kept = (cut: string) => cut.replace(/….*$/, "").trimEnd();

function sweep(cut: (room: number) => string, whole: string): { room: number; text: string }[] {
  const out: { room: number; text: string }[] = [];
  for (let room = textWidth("…", 10); room <= textWidth(whole, 10) + 1; room += 0.05)
    out.push({ room, text: cut(room) });
  return out;
}

describe.each([
  ["a space", " "],
  ["a no-break space", NBSP],
  ["a narrow no-break space", NNBSP],
])("a figure grouped with %s is kept whole or dropped whole, at every width", (_n, gap) => {
  const figure = ["1", "200", "000"].join(gap);
  const label = `Omsætning ${figure} kr`;
  // A prefix of the word, or the word and the whole figure (and whatever follows it): never a piece of the figure.
  const allowed = (k: string) => "Omsætning".startsWith(k) || k.startsWith(`Omsætning ${figure}`);

  it("ellipsize", () => {
    const bad = sweep((room) => ellipsize(label, 10, false, room), label)
      .filter((r) => !allowed(kept(r.text)))
      .map((r) => `${r.room.toFixed(2)}: ${JSON.stringify(r.text)}`);
    expect(bad).toEqual([]);
    // Cut at all, and not only at the extremes.
    expect(sweep((room) => ellipsize(label, 10, false, room), label).some((r) => kept(r.text) === "Omsætning")).toBe(
      true,
    );
  });

  it("ellipsizeName", () => {
    const bad = sweep(
      (room) => ellipsizeName(`Omsætning ${figure} kr`, "45%", 10, false, room, "value"),
      label + " 45%",
    )
      .filter((r) => /…/.test(r.text) && !allowed(kept(r.text)))
      .map((r) => `${r.room.toFixed(2)}: ${JSON.stringify(r.text)}`);
    expect(bad).toEqual([]);
  });
});
