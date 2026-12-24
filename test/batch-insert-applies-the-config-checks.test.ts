// @vitest-environment jsdom
import { describe, expect, it, vi } from "vitest";
import { installHost, makeSlide } from "./helpers/office-host";
import { $, bootPane, sleep } from "./helpers/pane-boot";

/**
 * INSERT BATCH CHECKS EACH CONFIG LIKE THE JSON BOX, A LINK AND A TEMPLATE DO.
 *
 * The box, a `#c=` link and a template refuse a config that is not a chart or names a kind the engine does not know
 * (`refusedShape`), and repair the style inside it (`withSafeStyle`: at most 64 palette colours, only the ten style
 * fields). Insert batch went from the box straight to the deck's tag: an unknown kind was stored (the slide shows
 * columns), and a 5,000-colour palette with 200 KB of junk reached the tag.
 */
const hold = vi.hoisted(() => ({ tags: [] as string[] }));
vi.mock("../src/render/powerpoint", async (importOriginal) => {
  const real = await importOriginal<typeof import("../src/render/powerpoint")>();
  return {
    ...real,
    insertSceneIntoSlide: async (scene: unknown, opts: { tagData?: string } = {}, onPhase?: unknown) => {
      if (opts.tagData) hold.tags.push(opts.tagData);
      return (real.insertSceneIntoSlide as (...a: unknown[]) => unknown)(scene, opts, onPhase);
    },
  };
});

const data = { categories: ["A", "B"], series: [{ name: "S", values: [1, 2] }] };
const runBatch = async (list: unknown[], wait: number) => {
  installHost([makeSlide("s1")]);
  await bootPane();
  hold.tags.length = 0;
  ($("json-io") as HTMLTextAreaElement).value = JSON.stringify(list);
  $("json-insert-batch").click();
  await sleep(wait);
  return $("host-note").textContent ?? "";
};

describe("Insert batch applies the config checks", () => {
  it("skips a config of an unknown kind, says why, and still inserts the rest", async () => {
    const note = await runBatch(
      [
        { kind: "notakind", title: "Bad", width: 480, height: 300, data },
        { kind: "stacked", title: "Good", width: 480, height: 300, data },
      ],
      2500,
    );
    expect(
      hold.tags.filter((t) => t.includes("notakind")),
      "a tag stored the unknown kind",
    ).toEqual([]);
    expect(hold.tags.length, "the good chart was inserted").toBe(1);
    expect(note).toMatch(/Skipped 1 chart/);
    expect(note).toMatch(/chart 1 "Bad": "notakind" is not a chart type SSF Charts knows/);
    expect(note, "the reason ends in a full stop and the template adds another").not.toMatch(/\.\./);
  }, 30000);

  it("skips an entry that is not a chart", async () => {
    const note = await runBatch([null, { kind: "stacked", width: 480, height: 300, data }], 2500);
    expect(hold.tags.length).toBe(1);
    expect(note).toMatch(/chart 1: That is valid JSON, but not a chart/);
    expect(note).not.toMatch(/\.\./);
  }, 30000);

  it("repairs a hostile style before it is stored in the tag", async () => {
    const style = { fontSize: 1e9, junk: "x".repeat(200000), palette: Array.from({ length: 5000 }, () => "#123456") };
    await runBatch([{ kind: "stacked", width: 480, height: 300, style, data }], 2500);
    expect(hold.tags.length, "inserted").toBe(1);
    const stored = JSON.parse(hold.tags[0]);
    expect(hold.tags[0].length, "tag size").toBeLessThan(20000);
    expect(stored.style.junk).toBeUndefined();
    expect(stored.style.palette.length).toBeLessThanOrEqual(64);
  }, 30000);

  it("quotes a skipped chart's title cut, however long it is, and not in the middle of a pair", async () => {
    const title = "T".repeat(78) + "\u{1F600}" + "x".repeat(5000);
    const note = await runBatch([{ kind: "notakind", title, width: 480, height: 300, data }], 2500);
    expect(note).toContain('chart 1 "' + "T".repeat(78) + '…"');
    expect(note.length, "the note repeated the title in full").toBeLessThan(400);
  }, 30000);
});
