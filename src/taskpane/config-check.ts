import { fewFields, MAX_CATEGORIES, MAX_OFFSETS } from "../core/chart";
import { MAX_COLOUR_CHARS } from "../core/color";
import { clipDeckText } from "../core/deck-text";
import { MAX_DECORATION_ITEMS } from "../core/node-estimate";
import { isChartKind } from "../core/samples";
import type { ChartConfig } from "../core/types";
import { hasStyleKeys, repairStoredStyle } from "./style-check";

/**
 * The checks a chart config gets before the pane stores or draws it, in one place so that every way in applies the
 * same ones: the JSON box, a shared link and a template (through `refusedShape` and `applyConfig`), and Insert batch,
 * which went straight from the box to the deck's tag and skipped both.
 */

/** A refusal, in the pane's own words: the sentence (a key of the i18n catalogue) and what fills it in. */
export interface ShapeRefusal {
  text: string;
  params?: Record<string, string | number>;
}

const isObject = (v: unknown): v is Record<string, unknown> => !!v && typeof v === "object" && !Array.isArray(v);

/** Levels of lists and objects inside one another in a chart; a real one has five or six. */
const MAX_LEVELS = 32;

/**
 * Is the config nested deeper than any chart is? A field no one reads, a hundred thousand lists inside one another, is 200 KB in
 * a deck and loads, and then no `JSON.stringify` can write the chart back: Update, Same scale over the whole deck, Explode and
 * the exports all ended in "Maximum call stack size exceeded".
 */
export function tooDeep(value: unknown, levels = MAX_LEVELS): boolean {
  if (typeof value !== "object" || value === null) return false;
  if (levels === 0) return true;
  return (Array.isArray(value) ? value : Object.values(value)).some((v: unknown) => tooDeep(v, levels - 1));
}

/**
 * Why `one` is not a chart the pane can read, or null when it is. `parsed` is what was pasted (a list is refused when
 * empty); `one` is the config itself. `fromLink` words the refusal for a shared link, which has no JSON box to point at.
 * See `refusedShape` (export-io.ts) for what each refusal replaced.
 */
export function shapeRefusal(parsed: unknown, one: unknown, fromLink = false): ShapeRefusal | null {
  if (Array.isArray(parsed) && parsed.length === 0) return { text: "That list has no charts in it." };
  // Whole sentences, not built from parts: each is a key of the i18n catalogue.
  // An exported style pasted into the JSON box: the other direction (style-ui.ts) already names the right button.
  if (!fromLink && isObject(one) && one.data === undefined && one.kind === undefined && hasStyleKeys(one))
    return { text: "That is a style, not a chart — use Import style instead." };
  if (!isObject(one) || !isObject(one.data))
    return {
      text: fromLink
        ? 'That link does not hold a chart: a chart is an object with a "data" part holding categories and series.'
        : 'That is valid JSON, but not a chart: a chart is an object with a "data" part holding categories and series.',
    };
  if (tooDeep(one))
    return { text: "That chart has lists or objects nested deeper than any chart has, so it was not opened." };
  const { categories, series } = one.data;
  if (!Array.isArray(categories) || !Array.isArray(series))
    return {
      text: fromLink
        ? 'That link does not hold a chart: "data" must hold a list of "categories" and a list of "series".'
        : 'That is valid JSON, but not a chart: "data" must hold a list of "categories" and a list of "series".',
    };
  // Each series is an object whose "values" is a list: one without threw "Cannot read properties of undefined
  // (reading '0')" out of `stateFromConfig`. A name of another type is coerced to text by the pane, so it is not refused.
  if (!series.every((x) => isObject(x) && Array.isArray(x.values)))
    return {
      text: fromLink
        ? 'That link does not hold a chart: every entry of "series" must be an object with a list of values.'
        : 'That is valid JSON, but not a chart: every entry of "series" must be an object with a list of values.',
    };
  // A kind the engine does not know is drawn as a default column chart (`buildChart`'s `layoutColumns`), so storing it
  // would put a type in the tag that is not what the slide shows. A config with no kind at all is left to the pane.
  if (one.kind !== undefined && typeof one.kind !== "string")
    return {
      text: 'The chart type ("kind") must be text, such as "stacked", not {value}.',
      // 1e999 parses to Infinity, which JSON.stringify spells "null": a number is named as it is.
      params: {
        value: clipDeckText(
          typeof one.kind === "number" ? String(one.kind) : (JSON.stringify(one.kind) ?? String(one.kind)),
          40,
        ),
      },
    };
  if (one.kind !== undefined && !isChartKind(one.kind))
    return {
      text: '"{kind}" is not a chart type SSF Charts knows.',
      params: { kind: clipDeckText(String(one.kind), 40) },
    };
  return null;
}

/**
 * A style carried INSIDE a chart config (a JSON box paste, a `#c=` link, a saved template, a deck's tag, an Insert
 * batch list) read the way the engine reads one, with the keys and lengths a hostile value needs cut: a 200,000-colour
 * palette or `fontSize: 1e9` there went into the pane's state and from it into every inserted chart's tag (about 1 MB),
 * under a green "Done". It is the lenient `repairStoredStyle` that a stored style gets, not the strict style-file
 * check: a chart pasted with one bad colour still draws, as the engine draws it (that slot takes the default colour),
 * and nothing is dropped that the engine would have painted. A palette is cut to 64 colours; a chart read OFF A SLIDE
 * (`fromDeck`) keeps up to a colour per category (the most a chart holds), because a pie of 70 slices cycles its
 * palette by slice and cutting it would redraw an existing chart in other colours. A series' own colours are held to the same
 * length as a palette colour (`MAX_COLOUR_CHARS`, see `withShortSeriesColours`). The config passed in is not touched.
 */
export function withSafeStyle(cfg: ChartConfig, fromDeck: boolean): ChartConfig {
  return withShortSeriesColours(withRepairedStyle(withPlainObjects(cfg), fromDeck));
}

/** The parts of a config that are objects: the pane and the engine spread them, and a string spread is one entry per character. */
const OBJECT_PARTS = [
  "numberFormat",
  "labels",
  "pie",
  "waterfall",
  "decorations",
  "scale",
  "axisBreak",
  "boxplot",
  "heatmap",
  "combo",
  "multiples",
  "scatter",
  "radar",
  "gantt",
  "butterfly",
  "tilemap",
  "otherBucket",
  "labelOffsets",
] as const;

/** The decorations with no more entries in a list than are drawn, and few fields in each; the SAME object when nothing is cut. */
function fewDecorations(decor: object): object {
  const out: Record<string, unknown> = { ...decor };
  for (const [k, v] of Object.entries(decor)) {
    if (!Array.isArray(v)) out[k] = fewFields(v);
    else {
      // Entries that are no object do not count, as they do not for the engine.
      const entries =
        v.length > MAX_DECORATION_ITEMS ? v.filter((e) => !!e && typeof e === "object" && !Array.isArray(e)) : v;
      const kept = entries.slice(0, MAX_DECORATION_ITEMS).map((e: unknown) => fewFields(e));
      if (kept.length < v.length || kept.some((e, i) => e !== v[i])) out[k] = kept;
    }
  }
  return Object.entries(decor).some(([k, v]) => out[k] !== v) ? out : decor;
}

/**
 * The config with every object-valued part that is not a plain object taken out (`"numberFormat": "0.0%"` is an easy slip by hand, and
 * spread it became one entry per character: 100,000 characters went into the export, the tag, the template and the link as 1.2 MB).
 * A part with more fields than any part has is cut as the engine cuts it (`fewFields`): a million stray ones in a deck's chart were
 * copied and written out at every edit, up to seven seconds each time. The SAME object comes back when every part is fine.
 */
function withPlainObjects(cfg: ChartConfig): ChartConfig {
  let out: Record<string, unknown> | undefined;
  for (const k of OBJECT_PARTS) {
    const v = (cfg as unknown as Record<string, unknown>)[k];
    if (v == null) continue;
    const plain = typeof v === "object" && !Array.isArray(v);
    let kept = plain ? fewFields(v, k === "labelOffsets" ? MAX_OFFSETS : undefined) : undefined;
    if (kept && k === "decorations") kept = fewDecorations(kept);
    if (kept === v) continue;
    out ??= { ...cfg } as unknown as Record<string, unknown>;
    if (plain) out[k] = kept;
    else delete out[k];
  }
  return (out as unknown as ChartConfig | undefined) ?? cfg;
}

function withRepairedStyle(cfg: ChartConfig, fromDeck: boolean): ChartConfig {
  const style = cfg.style as unknown;
  if (style == null) return cfg;
  if (typeof style !== "object" || Array.isArray(style)) return { ...cfg, style: undefined };
  const safe = repairStoredStyle(style as Record<string, unknown>, fromDeck ? MAX_CATEGORIES : undefined);
  return { ...cfg, style: safe as ChartConfig["style"] };
}

const tooLong = (c: unknown): boolean => typeof c === "string" && c.trim().length > MAX_COLOUR_CHARS;

/**
 * A series' `color` and its per-category `colors` with every one longer than any colour is (`MAX_COLOUR_CHARS`, the
 * length a style colour is held to) taken out: `color` is dropped and a `colors` entry becomes null, the engine's own
 * "no colour here". The pane keeps a series colour as written (a colour it cannot read stays in the config and in the
 * tag), so a 40,000-character one went into every tag and to every swatch; nothing else about a colour is judged here,
 * and the SAME object comes back when no series has one.
 */
function withShortSeriesColours(cfg: ChartConfig): ChartConfig {
  const series = cfg.data?.series as unknown;
  if (!Array.isArray(series)) return cfg;
  let changed = false;
  const cleaned = series.map((s: Record<string, unknown>) => {
    if (!s || typeof s !== "object") return s;
    const colours = Array.isArray(s.colors) ? s.colors : null;
    const longOne = tooLong(s.color);
    const longList = colours?.some(tooLong) ?? false;
    if (!longOne && !longList) return s;
    changed = true;
    const { color, ...rest } = s;
    return {
      ...rest,
      ...(longOne ? {} : { color }),
      ...(colours && longList ? { colors: colours.map((c) => (tooLong(c) ? null : c)) } : {}),
    };
  });
  return changed ? { ...cfg, data: { ...cfg.data, series: cleaned as unknown as ChartConfig["data"]["series"] } } : cfg;
}
