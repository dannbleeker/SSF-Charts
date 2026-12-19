/**
 * Is a shape named in a chart's parts tag one that chart demonstrably drew?
 *
 * The parts tag is read out of a deck the user may not have written, and its
 * ids were once trusted outright: a tag listing the id of an unrelated text box
 * made "Update chart" delete it, or write a bar's geometry onto it. The tag
 * cannot be authenticated, so the shape itself has to say it is the chart's.
 *
 * What it can say is its name. Every node the layouts emit carries a name, and
 * the live adders write it to the shape (`shape.name = n.name`), possibly with a
 * suffix when one node draws several shapes (`-f0`, `-e1`, `-edge`).
 *
 * THE TEST IS THE ENGINE'S NAME GRAMMAR, NOT THE NEW SCENE'S NAMES. An earlier
 * version compared against the stems of the scene being drawn NOW, and so left
 * every old part the redraw no longer draws on the slide as an orphan (totals or
 * CAGR switched off, a kind change, a legend that went, a removed title). What
 * Update must delete is what the OLD drawing contained, which the new scene
 * cannot name. The grammar is every name any kind can emit: a stem the engine
 * uses (`ENGINE_STEMS`) followed by hyphen-separated alphanumeric segments
 * (`seg-0-2`, `cagr-line`, `legend-chip-3`, `title`, `tile-DE`). It also covers
 * charts drawn by older versions of the add-in, whose names differ only in
 * their segments.
 * `test/update-deletes-own-parts.test.ts` builds every kind with a broad set of
 * options and fails if an emitted name falls outside it, so the stem list cannot
 * fall behind the engine.
 *
 * A name PowerPoint gives itself ("TextBox 5", "Rectangle 12", "Picture 2",
 * "Google Shape;12;p3", a localized "Tekstfelt 4") or that a person typed with a
 * space or a capital first letter is outside the grammar, and is left alone. A
 * host that did not answer for the name is no evidence either, and the shape
 * stays.
 *
 * RESIDUAL: a user shape deliberately named with an engine stem ("title",
 * "bar-3", "line") and listed in a hostile tag can still be deleted. The tag cannot be
 * authenticated and the name is all the shape carries; that is accepted.
 *
 * ALSO OPEN: a chart A whose tag lists the untagged PARTS of a neighbouring
 * chart B whose own parts tag is gone. A listed id that is another chart's
 * anchor, or that another chart's parts tag names, is never deleted
 * (`partsNamedByAnotherChart`); B's bare parts carry nothing that tells them
 * from A's own, so that case cannot be closed from the shapes alone.
 */
import { loadedValue } from "./office-proxy-read";

/** Longer than any name the engine emits; a longer one is not ours (and is not worth testing). */
const MAX_NAME_LENGTH = 256;

/**
 * The first segment of every name the engine emits, whatever the kind or option.
 *
 * A WHITELIST, because the earlier grammar (any lowercase word) also accepted
 * the names people give their own shapes: "logo", "footer", "watermark",
 * "background", "slide-number", "company-logo". A hostile or damaged parts tag
 * listing those deleted them. The stems below are what the layouts, decorations
 * and element builders actually name their nodes with, gathered from a sweep of
 * every kind with every option toggled, plus the literal names in the engine's
 * source (older versions of the add-in emitted the same stems). The demo deck's
 * own labels ("note", "host", "subtitle", "build") are not here: they are slide
 * text, never an editable chart's parts.
 *
 * `test/update-deletes-own-parts.test.ts` sweeps the engine and fails when an
 * emitted stem is missing, so this list cannot fall behind it. A name that is
 * missing from here is left on the slide by Update (a visible, fixable stray);
 * a name wrongly here can delete a user's shape, so additions are deliberate.
 */
export const ENGINE_STEMS: ReadonlySet<string> = new Set(
  (
    "agenda area axis band bar baseline body box bracket breakout bump cagr callout cap category cell check col color combo " +
    "connector conversion datamark dendro dep diff dot drop error fill footnote forecast gantt gauge glyph grand grid " +
    "gridline group harvey header hole holiday kpi label leader legend line marginal marker mean median milestone month " +
    "outlier owner period point progress quadrant range remark row rule secondary seg section series size slice slope " +
    "spacer spark spoke stage stem step summary target tick tile tilemap timeline title today total trajectory trend value " +
    "variance violin waffle weekday weekend whisker wick x y"
  ).split(" "),
);

/** The segments after the stem: hyphen-separated alphanumerics (`seg-0-2`, `tile-DE`, `bar-3-f1`). */
const ENGINE_NAME = /^([a-z][a-z0-9]*)((?:-[A-Za-z0-9]+)*)$/;

/** A small-multiples panel's prefix: `p0-title`, `p12-seg-0`. */
const PANEL_STEM = /^p\d+$/;

/** True when `name` is an engine stem followed by the engine's segment shape. */
export function isEngineName(name: string): boolean {
  if (name.length > MAX_NAME_LENGTH) return false;
  const m = ENGINE_NAME.exec(name);
  return !!m && (ENGINE_STEMS.has(m[1]) || PANEL_STEM.test(m[1]));
}

/** True when the shape's loaded name is one the engine's naming grammar produces. */
export function drawnByEngine(shape: { name?: string } | undefined): boolean {
  if (!shape) return false;
  const name = loadedValue(() => shape.name);
  return typeof name === "string" && isEngineName(name);
}
