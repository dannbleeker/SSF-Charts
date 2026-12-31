/**
 * Pane localization. The app ships English-only. The strings the pane SAYS AT RUN
 * TIME — every `note()` and `t()` text — are catalogued here, so a language for
 * them is a translation-only, type-checked drop-in. That is not every string a
 * person can see: what a language reaches and what it does not is set out below,
 * because this header used to say "every user-facing string" and it was not so.
 *
 * ── Adding a language ────────────────────────────────────────────────────────
 * 1. Add one entry to `DICTS`, e.g. `de: { ...every key of EN, translated }`.
 *    Its type is `Record<StringKey, string>`, so TypeScript refuses to compile
 *    the dict until EVERY key is present — a missing translation is a build error,
 *    not a silent English fallback. `test/i18n.test.ts` double-checks at runtime.
 * 2. That's it for the strings listed as reached below. `localizePane`
 *    auto-selects it from the host display language (or `?lang=`) — the full tag
 *    first ("pt-BR"), then its primary subtag ("pt"), with Norwegian's "nb"/"nn"
 *    and "no" standing in for each other — and sets `<html lang>` to it; the DOM sweep
 *    re-skins the static markup it covers, and `t()` covers the runtime status
 *    strings — including the `{placeholder}` templates.
 *
 * ── Reached by a language ────────────────────────────────────────────────────
 *  - Every `note()` and `t()` text in the pane. `test/fix-k5-pane-state-and-ui.test.ts`
 *    reads the source and fails when one is not an `EN` key, or is built by
 *    interpolation (a key made at run time cannot be in the catalogue; give it a
 *    `{placeholder}` and pass the value in `params`).
 *  - Static markup text and input placeholders, but only on the elements in
 *    `LOCALIZE_SELECTOR` and only where the element's own text IS an `EN` key.
 *  - The numbers a chart prints, through `NumberFormat.locale` (separators and
 *    decimals), and the one word the pane feeds the engine, "Other", through
 *    `ChartConfig.labels.other` (`t("Other")`).
 *
 * ── NOT reached: English whatever the language or `NumberFormat.locale` ──────
 *  - Chart output beyond the numbers. Month names (Gantt ticks and spans, heatmap
 *    months) come from a fixed English list in `core/format.ts`, with a second copy
 *    in the heatmap layout. The words the engine itself injects — "Today", "Less"
 *    and "More", "no data", "CAGR n/a", "Gap" — are English literals. The alt text
 *    `describeChart` writes ("Gantt chart. 2 data series: …") is English. A chart
 *    set to da-DK therefore prints its numbers the Danish way and the rest in
 *    English.
 *  - Pane text that is not a run-time status string: much of the static markup is
 *    not an `EN` key (Cancel, Size, Fill, Insert as picture, …) or sits outside
 *    `LOCALIZE_SELECTOR`; the labels of the controls `renderOptions` builds (Axis
 *    scale min, Segment order, Labels: decimals, …) are plain text and not keys;
 *    `title` and `aria-label` attributes are never translated (`translateTree`
 *    handles element text and input placeholders only); and the sentence
 *    `core/insert-cost.ts` writes for the slow-insert offer is English.
 *  - The name of the step in "PowerPoint did not respond while {what}": it is the log's.
 *  - The Testing panel (`harness-ui.ts`) and the in-host battery (`selftest.ts`):
 *    developer tools, in English by design and outside the test above.
 */
import { errorText, NO_ERROR_DETAIL } from "../render/office-error-text";
import { eachSaid } from "../render/said";
import { SCENE_TOO_LARGE } from "../render/scene-limit";
import { pushAll } from "../core/agg";

/**
 * The canonical catalogue of every translatable string — UI chrome, runtime
 * status messages, `{placeholder}` templates, insert-phase words, and the one
 * engine label. English maps to itself; this object IS the key set a language
 * must cover.
 */
export const EN = {
  // Step headings, panel & tab titles.
  "1 · Chart type": "1 · Chart type",
  "2 · Data": "2 · Data",
  "3 · Decorations": "3 · Decorations",
  "Preview & size": "Preview & size",
  Elements: "Elements",
  "Automation (JSON)": "Automation (JSON)",
  Agenda: "Agenda",
  // Action buttons.
  "Insert into slide": "Insert into slide",
  "Insert as new": "Insert as new",
  "Edit selected chart": "Edit selected chart",
  "Skip the grid": "Skip the grid",
  "Same scale (deck)": "Same scale (deck)",
  "Same scale (selection)": "Same scale (selection)",
  "Download SVG": "Download SVG",
  "Download PNG": "Download PNG",
  "Copy chart link": "Copy chart link",
  "Update chart": "Update chart",
  "Same scale": "Same scale",
  "PowerPoint refused pictures and left {n} shapes of them on the slides — delete them by hand.":
    "PowerPoint refused pictures and left {n} shapes of them on the slides — delete them by hand.",
  "PowerPoint refused pictures, and did not confirm their shapes were removed, so some may still be on the slides — check the slides.":
    "PowerPoint refused pictures, and did not confirm their shapes were removed, so some may still be on the slides — check the slides.",
  "Explode to native shapes": "Explode to native shapes",
  "Stopped — the chart it was drawing is as it was.": "Stopped — the chart it was drawing is as it was.",
  "Highlight (0 = none)": "Highlight (0 = none)",
  "Chart loaded — press Update chart to change it on the slide.":
    "Chart loaded — press Update chart to change it on the slide.",
  "Insert agenda slides": "Insert agenda slides",
  "Export current": "Export current",
  Import: "Import",
  "Insert batch": "Insert batch",
  "Export style": "Export style",
  "Import style": "Import style",
  "Remove style": "Remove style",
  "Save style to deck": "Save style to deck",
  "Use deck style": "Use deck style",
  "Save as template": "Save as template",
  Delete: "Delete",
  Insert: "Insert",
  "Edit it": "Edit it",
  // Decoration & option labels.
  "Chart title": "Chart title",
  "Segment labels": "Segment labels",
  "Series labels": "Series labels",
  "Column totals": "Column totals",
  "Grand total": "Grand total",
  "Category labels": "Category labels",
  "Value axis": "Value axis",
  Gridlines: "Gridlines",
  "Horizontal (bar)": "Horizontal (bar)",
  "Connector lines": "Connector lines",
  "100% = note": "100% = note",
  "Auto-update chart": "Auto-update chart",
  "Total row": "Total row",
  "Datamark axis (ticks only)": "Datamark axis (ticks only)",
  "Thousands separator": "Thousands separator",
  "Use deck theme": "Use deck theme",
  // Chart-type families (grouped picker) + its search.
  "Columns & bars": "Columns & bars",
  "Line & area": "Line & area",
  "Parts of a whole": "Parts of a whole",
  Distribution: "Distribution",
  Correlation: "Correlation",
  "Matrix & spatial": "Matrix & spatial",
  "Search chart types…": "Search chart types…",
  "No chart type matches that search.": "No chart type matches that search.",
  // Format group names.
  Labels: "Labels",
  "Axes & scale": "Axes & scale",
  Analysis: "Analysis",
  "Colours & style": "Colours & style",
  // Datasheet help.
  "Paste straight from Excel — special data rows": "Paste straight from Excel — special data rows",

  // Runtime status — plain messages.
  "Working…": "Working…",
  "Waiting for your choice below.": "Waiting for your choice below.",
  "Done.": "Done.",
  Stop: "Stop",
  "No free room on the slide, so the {what} was placed over what is there. Drag it where you want it.":
    "No free room on the slide, so the {what} was placed over what is there. Drag it where you want it.",
  "Placed beside what is on the slide — drag or resize it as you like.":
    "Placed beside what is on the slide — drag or resize it as you like.",
  "Placed beside what is on the slide and scaled to fit — drag or resize it as you like.":
    "Placed beside what is on the slide and scaled to fit — drag or resize it as you like.",
  "Stopping…": "Stopping…",
  "Stopping — waiting for PowerPoint to finish the step it is on.":
    "Stopping — waiting for PowerPoint to finish the step it is on.",
  "Stopped — anything already drawn was kept.": "Stopped — anything already drawn was kept.",
  "Stopped — the agenda slide it had added was removed.": "Stopped — the agenda slide it had added was removed.",
  "Stopped — the {n} agenda slides it had added were removed.":
    "Stopped — the {n} agenda slides it had added were removed.",
  "Stopped — an agenda slide it had added may still be in the deck.":
    "Stopped — an agenda slide it had added may still be in the deck.",
  "Stopped — {n} agenda slides it had added may still be in the deck.":
    "Stopped — {n} agenda slides it had added may still be in the deck.",
  "An agenda slide it may have added could not be told apart from yours and was left in the deck.":
    "An agenda slide it may have added could not be told apart from yours and was left in the deck.",
  "Up to {n} agenda slides it may have added could not be told apart from yours and were left in the deck.":
    "Up to {n} agenda slides it may have added could not be told apart from yours and were left in the deck.",
  "That chart is no longer on the slide. If you undid the last update, select the chart on the slide and press Edit it. Otherwise insert it again.":
    "That chart is no longer on the slide. If you undid the last update, select the chart on the slide and press Edit it. Otherwise insert it again.",
  "That chart is no longer on the slide, but loose chart shapes are. If you ungrouped it, its settings went with the group, and grouping the shapes again does not bring them back: delete its shapes before you insert it again.":
    "That chart is no longer on the slide, but loose chart shapes are. If you ungrouped it, its settings went with the group, and grouping the shapes again does not bring them back: delete its shapes before you insert it again.",
  "The add-in can't find that chart by its settings any more. It may still be on the slide — check the slide before inserting it again.":
    "The add-in can't find that chart by its settings any more. It may still be on the slide — check the slide before inserting it again.",
  "PowerPoint would not look up one of the chart's shapes, so the update did not finish.":
    "PowerPoint would not look up one of the chart's shapes, so the update did not finish.",
  "PowerPoint would not confirm that chart is still on the slide, so it was left as it is.":
    "PowerPoint would not confirm that chart is still on the slide, so it was left as it is.",
  "Chart loaded — edits will update it in place.": "Chart loaded — edits will update it in place.",
  "Chart loaded from a shared link.": "Chart loaded from a shared link.",
  "Chart config loaded.": "Chart config loaded.",
  "Style exported — share the JSON as your corporate style file.":
    "Style exported — share the JSON as your corporate style file.",
  "Style imported — applied to every chart from this pane.": "Style imported — applied to every chart from this pane.",
  "Style imported — its palette of {n} colours was cut to the first {max}, and it is applied to every chart from this pane.":
    "Style imported — its palette of {n} colours was cut to the first {max}, and it is applied to every chart from this pane.",
  "Style saved into this deck — it travels with the file.": "Style saved into this deck — it travels with the file.",
  "Nothing to save — no style is in force in this pane. Import one first.":
    "Nothing to save — no style is in force in this pane. Import one first.",
  "This host cannot store a deck style (needs PowerPointApi 1.7).":
    "This host cannot store a deck style (needs PowerPointApi 1.7).",
  "This host cannot read a deck style (needs PowerPointApi 1.7).":
    "This host cannot read a deck style (needs PowerPointApi 1.7).",
  "Using this deck's own style.": "Using this deck's own style.",
  "The chart that is open keeps its own {fields}.": "The chart that is open keeps its own {fields}.",
  "This deck carries no style — charts use the default style.":
    "This deck carries no style — charts use the default style.",
  "This deck carries no style — using yours.": "This deck carries no style — using yours.",
  "The selection is not an SSF chart — select an inserted chart group first.":
    "The selection is not an SSF chart — select an inserted chart group first.",
  "{n} charts are selected — select one chart and try again. Nothing was changed.":
    "{n} charts are selected — select one chart and try again. Nothing was changed.",
  "The selected chart sits inside a group you made — ungroup it first, then select the chart.":
    "The selected chart sits inside a group you made — ungroup it first, then select the chart.",
  "1 selected chart sits inside a group you made — ungroup it first, then try again. Nothing was changed.":
    "1 selected chart sits inside a group you made — ungroup it first, then try again. Nothing was changed.",
  "{n} selected charts were grouped by you — ungroup them first, then try again. Nothing was changed.":
    "{n} selected charts were grouped by you — ungroup them first, then try again. Nothing was changed.",
  "Same scale needs at least two charts in the deck that can share an axis.":
    "Same scale needs at least two charts in the deck that can share an axis.",
  "Same scale needs at least two charts among the selected that can share an axis.":
    "Same scale needs at least two charts among the selected that can share an axis.",
  "Select two or more charts (Ctrl-click), then apply Same scale.":
    "Select two or more charts (Ctrl-click), then apply Same scale.",
  "Couldn't encode the PNG on this browser.": "Couldn't encode the PNG on this browser.",
  "Couldn't render the preview to PNG.": "Couldn't render the preview to PNG.",
  "Shareable chart link copied to the clipboard.": "Shareable chart link copied to the clipboard.",
  "Clipboard blocked, so the link replaced what was in the JSON box and is selected there: copy it from there.":
    "Clipboard blocked, so the link replaced what was in the JSON box and is selected there: copy it from there.",
  "Clipboard blocked, so the link is selected in the JSON box: copy it from there.":
    "Clipboard blocked, so the link is selected in the JSON box: copy it from there.",
  "Not running inside PowerPoint — use Download SVG, or sideload the manifest to insert native shapes.":
    "Not running inside PowerPoint — use Download SVG, or sideload the manifest to insert native shapes.",

  // Runtime status — {placeholder} templates (filled by t(key, params)).
  "Failed: {error}": "Failed: {error}",
  "1 chart was not rescaled and is unchanged: {which}.": "1 chart was not rescaled and is unchanged: {which}.",
  "It was not rescaled and is unchanged.": "It was not rescaled and is unchanged.",
  "They were not rescaled and are unchanged.": "They were not rescaled and are unchanged.",
  "{n} charts were not rescaled and are unchanged: {which}.":
    "{n} charts were not rescaled and are unchanged: {which}.",
  "PowerPoint did not say whether a second copy of the chart is on the slide. If there is one, delete it by hand.":
    "PowerPoint did not say whether a second copy of the chart is on the slide. If there is one, delete it by hand.",
  "PowerPoint kept 1 extra shape on the slide (a second copy) — delete it by hand.":
    "PowerPoint kept 1 extra shape on the slide (a second copy) — delete it by hand.",
  "PowerPoint kept {n} extra shapes on the slide (a second copy) — delete them by hand.":
    "PowerPoint kept {n} extra shapes on the slide (a second copy) — delete them by hand.",
  "Try again.": "Try again.",
  "The slide that was added for the chart was empty and has been removed.":
    "The slide that was added for the chart was empty and has been removed.",
  "An empty slide was added for the chart and is still in the deck — delete it.":
    "An empty slide was added for the chart and is still in the deck — delete it.",
  "The slide that was added for the chart is still in the deck and holds some of its shapes — delete it.":
    "The slide that was added for the chart is still in the deck and holds some of its shapes — delete it.",
  "Waiting for the action before this one to finish.": "Waiting for the action before this one to finish.",
  "Answer the question below first. This action starts after it.":
    "Answer the question below first. This action starts after it.",
  "The action before it: {said}": "The action before it: {said}",
  "A slide was added for the chart and may still be in the deck — check the deck.":
    "A slide was added for the chart and may still be in the deck — check the deck.",
  "The slide added for the chart is not in the deck, so anything drawn is on the slide you had selected. If the added slide is there, it is empty — delete it.":
    "The slide added for the chart is not in the deck, so anything drawn is on the slide you had selected. If the added slide is there, it is empty — delete it.",
  "The slide added for the chart is not in the deck, so the chart went on the slide you had selected. If the added slide is there, it is empty — delete it.":
    "The slide added for the chart is not in the deck, so the chart went on the slide you had selected. If the added slide is there, it is empty — delete it.",
  "Nothing was changed: the chart on the slide is as it was.":
    "Nothing was changed: the chart on the slide is as it was.",
  "The chart on the slide is as it was.": "The chart on the slide is as it was.",
  "Stopped — the chart on the slide is as it was.": "Stopped — the chart on the slide is as it was.",
  "Stopped — nothing was changed.": "Stopped — nothing was changed.",
  "Stopped — nothing was changed: the chart on the slide is as it was.":
    "Stopped — nothing was changed: the chart on the slide is as it was.",
  "Press {control} again (or Undo).": "Press {control} again (or Undo).",
  "Select it on the slide and press Edit it, then Update chart.":
    "Select it on the slide and press Edit it, then Update chart.",
  "Select it on the slide and press Edit it, then Update chart (or Undo).":
    "Select it on the slide and press Edit it, then Update chart (or Undo).",
  "PowerPoint would not say what was selected when you pressed, so nothing was changed. Select what you want and press the button again.":
    "PowerPoint would not say what was selected when you pressed, so nothing was changed. Select what you want and press the button again.",
  "That chart sits inside a group you made — ungroup it first, then try again. Nothing was changed.":
    "That chart sits inside a group you made — ungroup it first, then try again. Nothing was changed.",
  "A chart you had selected could not be found again when its turn came, so nothing was changed. Select what you want and press the button again.":
    "A chart you had selected could not be found again when its turn came, so nothing was changed. Select what you want and press the button again.",
  "The chart on the slide may no longer match its data: PowerPoint stopped part-way through updating it, so some of its shapes are old and some new. Don't use it as it is.":
    "The chart on the slide may no longer match its data: PowerPoint stopped part-way through updating it, so some of its shapes are old and some new. Don't use it as it is.",
  "The chart on the slide may no longer match its data: PowerPoint stopped part-way through updating it and would not say how far it got. Don't use it as it is.":
    "The chart on the slide may no longer match its data: PowerPoint stopped part-way through updating it and would not say how far it got. Don't use it as it is.",
  "Stopped part-way through the update: the chart on the slide may no longer match its data (some of its shapes are old and some new). Don't use it as it is.":
    "Stopped part-way through the update: the chart on the slide may no longer match its data (some of its shapes are old and some new). Don't use it as it is.",
  "Stopped part-way through the update: the chart on the slide may no longer match its data (PowerPoint would not say how far it got). Don't use it as it is.":
    "Stopped part-way through the update: the chart on the slide may no longer match its data (PowerPoint would not say how far it got). Don't use it as it is.",
  "1 chart may no longer match its data: {which}. It was only rescaled part-way. Don't use it as it is. Press Same scale again (or Undo).":
    "1 chart may no longer match its data: {which}. It was only rescaled part-way. Don't use it as it is. Press Same scale again (or Undo).",
  "{n} charts may no longer match their data: {which}. They were only rescaled part-way. Don't use them as they are. Press Same scale again (or Undo).":
    "{n} charts may no longer match their data: {which}. They were only rescaled part-way. Don't use them as they are. Press Same scale again (or Undo).",
  // A style import that kept some fields and dropped others (style-ui.ts).
  "Its font, {font}, was not used: charts keep Segoe UI, because they are measured with it.":
    "Its font, {font}, was not used: charts keep Segoe UI, because they are measured with it.",
  "Its palette of {n} colours was cut to the first {max}, which is what a deck style holds.":
    "Its palette of {n} colours was cut to the first {max}, which is what a deck style holds.",
  "PowerPoint did not confirm that the style was saved into this deck. Save it again to be sure.":
    "PowerPoint did not confirm that the style was saved into this deck. Save it again to be sure.",
  "Could not save the style into this deck. Try again.": "Could not save the style into this deck. Try again.",
  "Its palette of {n} colours was cut to the first {max}.": "Its palette of {n} colours was cut to the first {max}.",
  "Style imported without {keys}, which could not be used — applied to every chart from this pane.":
    "Style imported without {keys}, which could not be used — applied to every chart from this pane.",
  "{name} had {values} for {categories}, and {more} more series had too many as well: those past the last category belong to none and were left out.":
    "{name} had {values} for {categories}, and {more} more series had too many as well: those past the last category belong to none and were left out.",
  "1 value": "1 value",
  "{n} values": "{n} values",
  "{name} had {values} for {categories}: those past the last category belong to none and were left out.":
    "{name} had {values} for {categories}: those past the last category belong to none and were left out.",
  // JSON import: valid JSON that is not a chart, said without the JavaScript exception (config-check.ts).
  "That list has no charts in it.": "That list has no charts in it.",
  "That chart has lists or objects nested deeper than any chart has, so it was not opened.":
    "That chart has lists or objects nested deeper than any chart has, so it was not opened.",
  // A chart config whose "kind" is not one the engine draws (config-check.ts).
  'The chart type ("kind") must be text, such as "stacked", not {value}.':
    'The chart type ("kind") must be text, such as "stacked", not {value}.',
  "That is a style, not a chart — use Import style instead.":
    "That is a style, not a chart — use Import style instead.",
  '"{kind}" is not a chart type SSF Charts knows.': '"{kind}" is not a chart type SSF Charts knows.',
  'That is valid JSON, but not a chart: a chart is an object with a "data" part holding categories and series.':
    'That is valid JSON, but not a chart: a chart is an object with a "data" part holding categories and series.',
  'That is valid JSON, but not a chart: "data" must hold a list of "categories" and a list of "series".':
    'That is valid JSON, but not a chart: "data" must hold a list of "categories" and a list of "series".',
  'That is valid JSON, but not a chart: every entry of "series" must be an object with a list of values.':
    'That is valid JSON, but not a chart: every entry of "series" must be an object with a list of values.',
  'That link does not hold a chart: a chart is an object with a "data" part holding categories and series.':
    'That link does not hold a chart: a chart is an object with a "data" part holding categories and series.',
  'That link does not hold a chart: "data" must hold a list of "categories" and a list of "series".':
    'That link does not hold a chart: "data" must hold a list of "categories" and a list of "series".',
  'That link does not hold a chart: every entry of "series" must be an object with a list of values.':
    'That link does not hold a chart: every entry of "series" must be an object with a list of values.',
  // What `errorText` says for a throw that carries no message and no code (office-error-text.ts).
  "The action failed, and the host gave no reason.": "The action failed, and the host gave no reason.",
  // A scene past what a slide can hold, refused before anything is drawn (scene-limit.ts).
  [SCENE_TOO_LARGE]: SCENE_TOO_LARGE,
  // Auto-update is the one write path with no button behind it, so a failure
  // there has no clicked control to report against. It names itself, because a
  // user who pressed nothing needs to know WHICH thing failed. See `maybeAutoUpdate`.
  "Auto-update failed: {error}": "Auto-update failed: {error}",
  "Auto-update of the chart you edited before failed: {error}":
    "Auto-update of the chart you edited before failed: {error}",
  "About the chart you edited before:": "About the chart you edited before:",
  "Couldn't render PNG: {error}": "Couldn't render PNG: {error}",
  // A paste past what a sheet holds (datasheet.ts handlePaste): the rest was left out.
  "Pasted the first {rows} and {cols}; a chart holds at most {series} series and {categories}.":
    "Pasted the first {rows} and {cols}; a chart holds at most {series} series and {categories}.",
  // A config opened past what a chart holds (sheet-budget.ts, via applyConfig): the first part was kept.
  "Opened the first {series} series and {categories} of {wasSeries} × {wasCategories}; a chart holds at most {maxSeries} series and {maxCategories} categories, so the rest was left out.":
    "Opened the first {series} series and {categories} of {wasSeries} × {wasCategories}; a chart holds at most {maxSeries} series and {maxCategories} categories, so the rest was left out.",
  // A chart past what the grid mounts: the sheet shows a window of it and the chart keeps all of it (this one also past the chart's limits).
  "Opened the first {series} series and {categories} of {wasSeries} × {wasCategories}; a chart holds at most {maxSeries} series and {maxCategories} categories, so the rest was left out. The sheet shows the first {shownSeries} series and {shownCategories} of those; the chart keeps all of them, and Update writes all of them.":
    "Opened the first {series} series and {categories} of {wasSeries} × {wasCategories}; a chart holds at most {maxSeries} series and {maxCategories} categories, so the rest was left out. The sheet shows the first {shownSeries} series and {shownCategories} of those; the chart keeps all of them, and Update writes all of them.",
  "The sheet shows the first {shownSeries} series and {shownCategories} of {series} × {categories}; the chart keeps all of its data, and Update writes all of it.":
    "The sheet shows the first {shownSeries} series and {shownCategories} of {series} × {categories}; the chart keeps all of its data, and Update writes all of it.",
  // + Row, + Column or Transpose on a sheet that is only a window of the chart: refused, nothing changed.
  "This chart has more data than the sheet can show ({series} series × {categories}); edit its structure in Excel or reduce it first. Nothing was changed.":
    "This chart has more data than the sheet can show ({series} series × {categories}); edit its structure in Excel or reduce it first. Nothing was changed.",
  // A paste, + Row or + Column past the cell budget (sheet-budget.ts): the block was cut, or nothing was added.
  "Pasted the first {rows} and {cols}; the sheet can't grow while only part of the chart is shown, so the rest of the block was left out.":
    "Pasted the first {rows} and {cols}; the sheet can't grow while only part of the chart is shown, so the rest of the block was left out.",
  "Preview paused for a chart this large; Insert or Update draws it.":
    "Preview paused for a chart this large; Insert or Update draws it.",
  "Pasted the first {rows} and {cols}; the datasheet holds at most {maxCells} cells, so the rest of the block was left out.":
    "Pasted the first {rows} and {cols}; the datasheet holds at most {maxCells} cells, so the rest of the block was left out.",
  "The datasheet holds at most {maxCells} cells and this one has {rows} × {cols}; nothing was added.":
    "The datasheet holds at most {maxCells} cells and this one has {rows} × {cols}; nothing was added.",
  // + Row or + Column refused at the engine's limits (sheet-budget.ts `growNote`).
  "A chart holds at most {maxSeries} series; nothing was added.":
    "A chart holds at most {maxSeries} series; nothing was added.",
  "A chart holds at most {maxCategories} categories; nothing was added.":
    "A chart holds at most {maxCategories} categories; nothing was added.",
  // A paste whose value cells hold text, which the chart reads as gaps (datasheet.ts; the Excel page says the same).
  "1 data cell holds no number (text, an error such as #N/A, or TRUE/FALSE) and was read as empty.":
    "1 data cell holds no number (text, an error such as #N/A, or TRUE/FALSE) and was read as empty.",
  "{n} data cells hold no number (text, errors such as #N/A, or TRUE/FALSE) and were read as empty.":
    "{n} data cells hold no number (text, errors such as #N/A, or TRUE/FALSE) and were read as empty.",
  // A paste or a typed cell whose formulas give no number (datasheet.ts).
  "1 formula gave no number, so its cell counts as empty. Formulas can use + - * / % ( ), SUM, AVERAGE, MIN and MAX, with commas between arguments (not ;) and a point as the decimal sign (1.05, not 1,05).":
    "1 formula gave no number, so its cell counts as empty. Formulas can use + - * / % ( ), SUM, AVERAGE, MIN and MAX, with commas between arguments (not ;) and a point as the decimal sign (1.05, not 1,05).",
  "{n} formulas gave no number, so their cells count as empty. Formulas can use + - * / % ( ), SUM, AVERAGE, MIN and MAX, with commas between arguments (not ;) and a point as the decimal sign (1.05, not 1,05).":
    "{n} formulas gave no number, so their cells count as empty. Formulas can use + - * / % ( ), SUM, AVERAGE, MIN and MAX, with commas between arguments (not ;) and a point as the decimal sign (1.05, not 1,05).",
  "The sheet now has {rows} and {cols} of data.": "The sheet now has {rows} and {cols} of data.",
  // − Row or − Column with no cell chosen (datasheet.ts): a windowed sheet or a fresh grid has no cursor until one is clicked.
  "Click a cell in the row to remove first.": "Click a cell in the row to remove first.",
  "Click a cell in the column to remove first.": "Click a cell in the column to remove first.",
  // The same buttons when the cursor is on what cannot go, or the sheet is at its smallest.
  "The header row cannot be removed; click a cell in the row to remove first.":
    "The header row cannot be removed; click a cell in the row to remove first.",
  "The series-name column cannot be removed; click a cell in the column to remove first.":
    "The series-name column cannot be removed; click a cell in the column to remove first.",
  "A sheet keeps at least one row of data, so nothing was removed.":
    "A sheet keeps at least one row of data, so nothing was removed.",
  "A sheet keeps at least one column of data, so nothing was removed.":
    "A sheet keeps at least one column of data, so nothing was removed.",
  // ⇄ Transpose refused (datasheet.ts): it would turn more categories into series than a chart holds.
  "Transpose would make {series} series and {categories}; a chart holds at most {maxSeries} series and {maxCategories} categories. Nothing was changed.":
    "Transpose would make {series} series and {categories}; a chart holds at most {maxSeries} series and {maxCategories} categories. Nothing was changed.",
  "Style import failed: {error}": "Style import failed: {error}",
  "Invalid JSON: {error}": "Invalid JSON: {error}",
  "That is valid JSON, but not a chart this pane can open: {error}":
    "That is valid JSON, but not a chart this pane can open: {error}",
  "PowerPoint answered late, after the pane had stopped waiting. Check the slide before trying again.":
    "PowerPoint answered late, after the pane had stopped waiting. Check the slide before trying again.",
  "“{name}” is a starter and can't be deleted — only templates you saved yourself can.":
    "“{name}” is a starter and can't be deleted — only templates you saved yourself can.",
  "“{name}” was already deleted, so there is nothing to delete.":
    "“{name}” was already deleted, so there is nothing to delete.",
  "“{name}” was already deleted.": "“{name}” was already deleted.",
  "Pick one of your saved templates first, then press Delete.":
    "Pick one of your saved templates first, then press Delete.",
  "A template needs a name.": "A template needs a name.",
  "You have not saved any templates, so there is nothing to delete.":
    "You have not saved any templates, so there is nothing to delete.",
  "Imported style removed — charts now use {now}.": "Imported style removed — charts now use {now}.",
  "Imported style removed for now, but this browser would not delete the stored copy ({error}) — it comes back when the pane reloads. Charts use {now} meanwhile.":
    "Imported style removed for now, but this browser would not delete the stored copy ({error}) — it comes back when the pane reloads. Charts use {now} meanwhile.",
  "Radial bars start at zero.": "Radial bars start at zero.",
  "this deck's own style": "this deck's own style",
  "the default style": "the default style",
  "Not used here: a sunburst with parent names (A | B) prints no values.":
    "Not used here: a sunburst with parent names (A | B) prints no values.",
  "A logarithmic axis is never broken.": "A logarithmic axis is never broken.",
  "A Pareto chart's axis is not logarithmic.": "A Pareto chart's axis is not logarithmic.",
  "Greyed-out controls are not used on a sideways chart. Switch Horizontal off to use them; what is set is kept.":
    "Greyed-out controls are not used on a sideways chart. Switch Horizontal off to use them; what is set is kept.",
  'This chart is of a type ("{kind}") this version of SSF Charts does not know, perhaps from a newer one. It was not opened and nothing was changed.':
    'This chart is of a type ("{kind}") this version of SSF Charts does not know, perhaps from a newer one. It was not opened and nothing was changed.',
  "Undo delete": "Undo delete",
  "Deleted template “{name}”. Undo delete brings it back until your next action.":
    "Deleted template “{name}”. Undo delete brings it back until your next action.",
  "A template named “{name}” was saved after the delete, so it was left as it is.":
    "A template named “{name}” was saved after the delete, so it was left as it is.",
  "Restored template “{name}”.": "Restored template “{name}”.",
  "Couldn't restore that template — this browser is not letting the pane store data ({error}).":
    "Couldn't restore that template — this browser is not letting the pane store data ({error}).",
  "Nothing was pasted — the clipboard holds no text and no table the sheet can read. Copy the cells again, or paste them as plain text.":
    "Nothing was pasted — the clipboard holds no text and no table the sheet can read. Copy the cells again, or paste them as plain text.",
  "Nothing to import — {} is the default style, which every chart already uses. Add palette, fontSize, text or background to change it.":
    "Nothing to import — {} is the default style, which every chart already uses. Add palette, fontSize, text or background to change it.",
  "Same scale applied to {n} charts (max {max}).": "Same scale applied to {n} charts (max {max}).",
  "The maximum {max} comes from the Axis scale max set on {which}, so the axis does not follow the data — clear that box to let it.":
    "The maximum {max} comes from the Axis scale max set on {which}, so the axis does not follow the data — clear that box to let it.",
  "The maximum {max} comes from the Axis scale max set on {n} charts, {which}, so the axis does not follow the data — clear those boxes to let it.":
    "The maximum {max} comes from the Axis scale max set on {n} charts, {which}, so the axis does not follow the data — clear those boxes to let it.",
  "1 chart was rescaled, but PowerPoint would not save its settings back onto it — it is no longer editable from the pane. Undo (Ctrl+Z) restores it.":
    "1 chart was rescaled, but PowerPoint would not save its settings back onto it — it is no longer editable from the pane. Undo (Ctrl+Z) restores it.",
  "{n} charts were rescaled, but PowerPoint would not save their settings back onto them — they are no longer editable from the pane. Undo (Ctrl+Z) restores them.":
    "{n} charts were rescaled, but PowerPoint would not save their settings back onto them — they are no longer editable from the pane. Undo (Ctrl+Z) restores them.",
  "1 chart was rescaled, but PowerPoint would not confirm its settings were kept. Click it and press Edit it to check.":
    "1 chart was rescaled, but PowerPoint would not confirm its settings were kept. Click it and press Edit it to check.",
  "{n} charts were rescaled, but PowerPoint would not confirm their settings were kept. Click one and press Edit it to check.":
    "{n} charts were rescaled, but PowerPoint would not confirm their settings were kept. Click one and press Edit it to check.",
  // Clauses that qualify "Same scale applied to {n} charts". Catalogued because they are
  // now composed WITH it: uncatalogued, a localised pane got a sentence that
  // was translated up to the full stop and English after it.
  '1 chart was too dense for this host and went in as a picture — "Explode to native shapes" turns it back in the desktop app.':
    '1 chart was too dense for this host and went in as a picture — "Explode to native shapes" turns it back in the desktop app.',
  '{n} charts were too dense for this host and went in as pictures — "Explode to native shapes" turns them back in the desktop app.':
    '{n} charts were too dense for this host and went in as pictures — "Explode to native shapes" turns them back in the desktop app.',
  "1 image chart fell back to native shapes.": "1 image chart fell back to native shapes.",
  "{n} image charts fell back to native shapes.": "{n} image charts fell back to native shapes.",
  "Inserting demo slides… {done} of {total}": "Inserting demo slides… {done} of {total}",
  'Loaded chart 1 of {total} — use "Insert batch" for all.': 'Loaded chart 1 of {total} — use "Insert batch" for all.',
  "Working… {phase}": "Working… {phase}",
  "Needs PowerPoint: this pane is open in a browser.": "Needs PowerPoint: this pane is open in a browser.",
  "PowerPoint has not answered for {secs}s. Look at the slide area: if PowerPoint is showing “Sorry, we ran into a problem”, click Refresh there — nothing behind that dialog can answer.":
    "PowerPoint has not answered for {secs}s. Look at the slide area: if PowerPoint is showing “Sorry, we ran into a problem”, click Refresh there — nothing behind that dialog can answer.",
  "PowerPoint has not answered for {secs}s. Look at the slide area: if PowerPoint is showing “Sorry, we ran into a problem”, click Refresh there — nothing behind that dialog can answer. If a test run was in progress, its steps are saved and “Download the crashed run” will offer them.":
    "PowerPoint has not answered for {secs}s. Look at the slide area: if PowerPoint is showing “Sorry, we ran into a problem”, click Refresh there — nothing behind that dialog can answer. If a test run was in progress, its steps are saved and “Download the crashed run” will offer them.",

  // Runtime status — what an Update, an Insert, Insert batch, Same scale, Explode
  // and the agenda say about what happened to the chart. Added when
  // `test/fix-k5-pane-state-and-ui.test.ts` began reading the source for every
  // `note()` and `t()` text: 28 literal ones in app.ts were not here, a further
  // eight were built by interpolation (`${shapes}`, `${missing}`) and so could
  // never be — they are `{placeholder}` templates now — and Insert batch's three
  // had replaced the "Inserted {n} chart(s) on the current slide." this file used
  // to hold, which no caller used any more. Catalogued, not translated.
  "Stopped before the original was removed — both slides are kept; delete the one you don't want.":
    "Stopped before the original was removed — both slides are kept; delete the one you don't want.",
  "Rebuilt that slide, but the original was kept — PowerPoint would not remove it, did not answer in time, or someone changed it while the new slide was built. The chart is on the new slide; check the original before you delete it.":
    "Rebuilt that slide, but the original was kept — PowerPoint would not remove it, did not answer in time, or someone changed it while the new slide was built. The chart is on the new slide; check the original before you delete it.",
  "Rebuilt that slide — PowerPoint would not redraw it in place. The chart is back, but the slide was REPLACED, so any speaker notes, transition or animation on it are gone (undo restores them). Select the chart to keep editing.":
    "Rebuilt that slide — PowerPoint would not redraw it in place. The chart is back, but the slide was REPLACED, so any speaker notes, transition or animation on it are gone (undo restores them). Select the chart to keep editing.",
  "Redrawn, but PowerPoint would not save the chart's settings back onto it — it is no longer editable from the pane. Undo (Ctrl+Z) brings the version before it back.":
    "Redrawn, but PowerPoint would not save the chart's settings back onto it — it is no longer editable from the pane. Undo (Ctrl+Z) brings the version before it back.",
  "Redrawn, but PowerPoint would not say where the new chart landed, so the pane has lost track of it. Click the chart and press Edit it to carry on.":
    "Redrawn, but PowerPoint would not say where the new chart landed, so the pane has lost track of it. Click the chart and press Edit it to carry on.",
  "Drawn as a picture — PowerPoint would not redraw the shapes.":
    "Drawn as a picture — PowerPoint would not redraw the shapes.",
  "The chart is on the slide, but PowerPoint would not save its settings onto it — the pane cannot re-open this one. Insert it again if you need to keep editing it.":
    "The chart is on the slide, but PowerPoint would not save its settings onto it — the pane cannot re-open this one. Insert it again if you need to keep editing it.",
  "The chart is on the slide, but PowerPoint would not confirm its settings were saved — if the pane can't reopen it, Undo (Ctrl+Z) and insert again.":
    "The chart is on the slide, but PowerPoint would not confirm its settings were saved — if the pane can't reopen it, Undo (Ctrl+Z) and insert again.",
  "1 chart went in, but PowerPoint would not confirm its settings were saved — if the pane can't reopen it, Undo (Ctrl+Z) and insert it again.":
    "1 chart went in, but PowerPoint would not confirm its settings were saved — if the pane can't reopen it, Undo (Ctrl+Z) and insert it again.",
  "No free room on the slide, so the chart was placed over what is there. Drag it where you want it.":
    "No free room on the slide, so the chart was placed over what is there. Drag it where you want it.",
  "Scaled to stay on the slide, and placed over what is there — drag or resize it as you like.":
    "Scaled to stay on the slide, and placed over what is there — drag or resize it as you like.",
  "Scaled to fit the space left on the slide — drag or resize it as you like.":
    "Scaled to fit the space left on the slide — drag or resize it as you like.",
  "Building a slide for it…": "Building a slide for it…",
  "Rebuilding that slide…": "Rebuilding that slide…",
  "That chart is already native shapes.": "That chart is already native shapes.",
  "PowerPoint stopped answering before Explode finished.": "PowerPoint stopped answering before Explode finished.",
  "Explode did not finish and nothing was changed: the picture is still on the slide. Try again.":
    "Explode did not finish and nothing was changed: the picture is still on the slide. Try again.",
  "Explode did not finish: the picture is no longer on the slide and the rebuilt chart is not there either. Press Undo (Ctrl+Z) to bring the picture back, then check the slide.":
    "Explode did not finish: the picture is no longer on the slide and the rebuilt chart is not there either. Press Undo (Ctrl+Z) to bring the picture back, then check the slide.",
  "Explode did not finish: the picture is no longer on the slide, and no whole rebuilt chart was found. The slide now holds 1 shape — look at it: it may be part of the rebuilt chart. Press Undo (Ctrl+Z) to bring the picture back if it is not.":
    "Explode did not finish: the picture is no longer on the slide, and no whole rebuilt chart was found. The slide now holds 1 shape — look at it: it may be part of the rebuilt chart. Press Undo (Ctrl+Z) to bring the picture back if it is not.",
  "Explode did not finish: the picture is no longer on the slide, and no whole rebuilt chart was found. The slide now holds {held} shapes — look at them: they may be the rebuilt chart, loose. Press Undo (Ctrl+Z) to bring the picture back if it is not.":
    "Explode did not finish: the picture is no longer on the slide, and no whole rebuilt chart was found. The slide now holds {held} shapes — look at them: they may be the rebuilt chart, loose. Press Undo (Ctrl+Z) to bring the picture back if it is not.",
  "The slide now holds 0 shapes.": "The slide now holds 0 shapes.",
  "Explode did not finish: only 1 of the rebuilt chart's {shapes} shapes is on the slide.":
    "Explode did not finish: only 1 of the rebuilt chart's {shapes} shapes is on the slide.",
  "Explode did not finish: only {found} of the rebuilt chart's {shapes} shapes are on the slide.":
    "Explode did not finish: only {found} of the rebuilt chart's {shapes} shapes are on the slide.",
  "The picture is still on the slide under it. Delete the new shapes, then try again.":
    "The picture is still on the slide under it. Delete the new shapes, then try again.",
  "Press Undo (Ctrl+Z) to bring the picture back, then check the slide.":
    "Press Undo (Ctrl+Z) to bring the picture back, then check the slide.",
  "PowerPoint would not say whether that chart is a picture, so nothing was changed. Try again; if it keeps happening, this PowerPoint can't tell, and the chart can be redrawn from the pane instead.":
    "PowerPoint would not say whether that chart is a picture, so nothing was changed. Try again; if it keeps happening, this PowerPoint can't tell, and the chart can be redrawn from the pane instead.",
  "Nothing to explode — the chart has no values to draw.": "Nothing to explode — the chart has no values to draw.",
  "Nothing to update — the chart has no values to draw. The chart on the slide is unchanged.":
    "Nothing to update — the chart has no values to draw. The chart on the slide is unchanged.",
  "Nothing was drawn — the chart has no values to draw.": "Nothing was drawn — the chart has no values to draw.",
  "Nothing was drawn — a scatter or bubble chart needs rows named X and Y.":
    "Nothing was drawn — a scatter or bubble chart needs rows named X and Y.",
  "Nothing to update — a scatter or bubble chart needs rows named X and Y. The chart on the slide is unchanged.":
    "Nothing to update — a scatter or bubble chart needs rows named X and Y. The chart on the slide is unchanged.",
  "Nothing to explode — a scatter or bubble chart needs rows named X and Y.":
    "Nothing to explode — a scatter or bubble chart needs rows named X and Y.",
  "Nothing was drawn — a candlestick chart needs rows named Open, High, Low and Close.":
    "Nothing was drawn — a candlestick chart needs rows named Open, High, Low and Close.",
  "Nothing to update — a candlestick chart needs rows named Open, High, Low and Close. The chart on the slide is unchanged.":
    "Nothing to update — a candlestick chart needs rows named Open, High, Low and Close. The chart on the slide is unchanged.",
  "Nothing to explode — a candlestick chart needs rows named Open, High, Low and Close.":
    "Nothing to explode — a candlestick chart needs rows named Open, High, Low and Close.",
  "The partly drawn chart remains on the slide ({n} of its shapes could not be removed).":
    "The partly drawn chart remains on the slide ({n} of its shapes could not be removed).",
  "PowerPoint refused the picture and left 1 shape of it on the slide — delete it by hand.":
    "PowerPoint refused the picture and left 1 shape of it on the slide — delete it by hand.",
  "PowerPoint refused the picture and left {n} shapes of it on the slide — delete them by hand.":
    "PowerPoint refused the picture and left {n} shapes of it on the slide — delete them by hand.",
  "PowerPoint refused the picture, and did not confirm its shape was removed, so one may still be on the slide — check the slide.":
    "PowerPoint refused the picture, and did not confirm its shape was removed, so one may still be on the slide — check the slide.",
  "Up to 1 shape from the failed draw may remain on the slide (PowerPoint did not confirm it was removed).":
    "Up to 1 shape from the failed draw may remain on the slide (PowerPoint did not confirm it was removed).",
  "Up to {n} shapes from the failed draw may remain on the slide (PowerPoint did not confirm they were removed).":
    "Up to {n} shapes from the failed draw may remain on the slide (PowerPoint did not confirm they were removed).",
  "Up to 1 shape from the failed draw remains on the slide (it could not be identified, so it was not removed).":
    "Up to 1 shape from the failed draw remains on the slide (it could not be identified, so it was not removed).",
  "The chart is on the slide, but PowerPoint did not confirm the list of its shapes was saved — an Update may draw the new chart and leave the old shapes where they are. Check the slide afterwards, or insert it again.":
    "The chart is on the slide, but PowerPoint did not confirm the list of its shapes was saved — an Update may draw the new chart and leave the old shapes where they are. Check the slide afterwards, or insert it again.",
  "The chart is on the slide, but PowerPoint would not save the list of its shapes — an Update will draw the new chart and leave the old shapes where they are. Delete them by hand afterwards, or insert it again.":
    "The chart is on the slide, but PowerPoint would not save the list of its shapes — an Update will draw the new chart and leave the old shapes where they are. Delete them by hand afterwards, or insert it again.",
  "{n} other old shapes could not be identified and were left on the slide.":
    "{n} other old shapes could not be identified and were left on the slide.",
  "1 other old shape could not be identified and was left on the slide.":
    "1 other old shape could not be identified and was left on the slide.",
  "At least 1 other old shape could not be identified and was left on the slide, and there may be more — check the slide.":
    "At least 1 other old shape could not be identified and was left on the slide, and there may be more — check the slide.",
  "At least {n} other old shapes could not be identified and were left on the slide, and there may be more — check the slide.":
    "At least {n} other old shapes could not be identified and were left on the slide, and there may be more — check the slide.",
  "PowerPoint did not confirm the old shapes were removed, so they may still be on the slide — check the slide.":
    "PowerPoint did not confirm the old shapes were removed, so they may still be on the slide — check the slide.",
  "Other old shapes could not be counted, and some may still be on the slide — check the slide.":
    "Other old shapes could not be counted, and some may still be on the slide — check the slide.",
  "PowerPoint did not list 1 of the new shapes, so part of the drawing may be missing — check the slide, and if so press Undo (Ctrl+Z) and try again.":
    "PowerPoint did not list 1 of the new shapes, so part of the drawing may be missing — check the slide, and if so press Undo (Ctrl+Z) and try again.",
  "PowerPoint did not list {n} of the new shapes, so part of the drawing may be missing — check the slide, and if so press Undo (Ctrl+Z) and try again.":
    "PowerPoint did not list {n} of the new shapes, so part of the drawing may be missing — check the slide, and if so press Undo (Ctrl+Z) and try again.",
  "1 shape could not be grouped and sits loose on the slide — move or delete it along with the rest.":
    "1 shape could not be grouped and sits loose on the slide — move or delete it along with the rest.",
  "{n} shapes could not be grouped and sit loose on the slide — move or delete them along with the rest.":
    "{n} shapes could not be grouped and sit loose on the slide — move or delete them along with the rest.",
  "{n} shapes could not be grouped and sit loose on the slide — move or delete them together.":
    "{n} shapes could not be grouped and sit loose on the slide — move or delete them together.",
  "At least 1 shape could not be grouped and sits loose on the slide — move or delete it along with the rest.":
    "At least 1 shape could not be grouped and sits loose on the slide — move or delete it along with the rest.",
  "At least {n} shapes could not be grouped and sit loose on the slide — move or delete them along with the rest.":
    "At least {n} shapes could not be grouped and sit loose on the slide — move or delete them along with the rest.",
  "{n} old shapes could not be removed — delete them by hand.":
    "{n} old shapes could not be removed — delete them by hand.",
  "1 old shape could not be removed — delete it by hand.": "1 old shape could not be removed — delete it by hand.",
  "PowerPoint did not confirm the list of this chart's shapes was saved, so the next Update may leave the old shapes beside the new chart.":
    "PowerPoint did not confirm the list of this chart's shapes was saved, so the next Update may leave the old shapes beside the new chart.",
  "PowerPoint would not save the list of this chart's shapes, so the next Update will leave the old shapes beside the new chart.":
    "PowerPoint would not save the list of this chart's shapes, so the next Update will leave the old shapes beside the new chart.",
  "PowerPoint stopped answering. If it shows an error or stays unresponsive, refresh the page, then check the slide.":
    "PowerPoint stopped answering. If it shows an error or stays unresponsive, refresh the page, then check the slide.",
  "Stopped.": "Stopped.",
  "{n} blank slides the add-in used while drawing may still be in the deck; delete those that are.":
    "{n} blank slides the add-in used while drawing may still be in the deck; delete those that are.",
  "PowerPoint refused the picture, so it was drawn as shapes instead.":
    "PowerPoint refused the picture, so it was drawn as shapes instead.",
  "PowerPoint refused the picture of 1 chart, so it was drawn as shapes instead.":
    "PowerPoint refused the picture of 1 chart, so it was drawn as shapes instead.",
  "PowerPoint refused the pictures of {n} charts, so they were drawn as shapes instead.":
    "PowerPoint refused the pictures of {n} charts, so they were drawn as shapes instead.",
  "A blank slide the add-in used while drawing could not be removed. It is the last slide; delete it by hand.":
    "A blank slide the add-in used while drawing could not be removed. It is the last slide; delete it by hand.",
  "A blank slide the add-in used while drawing may still be in the deck; delete it if it is.":
    "A blank slide the add-in used while drawing may still be in the deck; delete it if it is.",
  "At least 1 old shape could not be removed, and PowerPoint did not confirm the rest were — delete it by hand and check the slide.":
    "At least 1 old shape could not be removed, and PowerPoint did not confirm the rest were — delete it by hand and check the slide.",
  "At least {n} old shapes could not be removed, and PowerPoint did not confirm the rest were — delete those by hand and check the slide.":
    "At least {n} old shapes could not be removed, and PowerPoint did not confirm the rest were — delete those by hand and check the slide.",
  "Adding a slide…": "Adding a slide…",
  "Added on a slide of its own, as editable shapes. Select it and press Edit it to change it.":
    "Added on a slide of its own, as editable shapes. Select it and press Edit it to change it.",
  "PowerPoint would not say whether the slide was added. Look at the end of the deck before you insert the chart again.":
    "PowerPoint would not say whether the slide was added. Look at the end of the deck before you insert the chart again.",
  "PowerPoint would not say whether the rebuilt slide was added. This slide was left as it is; look for a new one right after it before you try again.":
    "PowerPoint would not say whether the rebuilt slide was added. This slide was left as it is; look for a new one right after it before you try again.",
  "Could not add the slide — inserting here as a picture.": "Could not add the slide — inserting here as a picture.",
  "Could not add a slide — inserting here instead.": "Could not add a slide — inserting here instead.",
  "An empty slide may have been added for the chart — delete it if it is in the deck.":
    "An empty slide may have been added for the chart — delete it if it is in the deck.",
  "Could not tell whether a slide was added — inserting here instead, and an empty slide may have been left in the deck.":
    "Could not tell whether a slide was added — inserting here instead, and an empty slide may have been left in the deck.",
  "Could not render the picture you chose.": "Could not render the picture you chose.",
  "The chart has the data from when you pressed Insert, not the edits made since.":
    "The chart has the data from when you pressed Insert, not the edits made since.",
  "This PowerPoint cannot draw {missing}, and cannot insert a picture either (that needs PowerPointApi 1.8). Drawing it as shapes — {missing} will be missing.":
    "This PowerPoint cannot draw {missing}, and cannot insert a picture either (that needs PowerPointApi 1.8). Drawing it as shapes — {missing} will be missing.",
  "This PowerPoint cannot draw {missing} — that needs a newer Office (PowerPointApi 1.10). Inserted as a picture so it is complete; it stays an image here.":
    "This PowerPoint cannot draw {missing} — that needs a newer Office (PowerPointApi 1.10). Inserted as a picture so it is complete; it stays an image here.",
  "This PowerPoint cannot draw {missing}, and it could not be turned into a picture either. Drawing it as shapes — {missing} will be missing.":
    "This PowerPoint cannot draw {missing}, and it could not be turned into a picture either. Drawing it as shapes — {missing} will be missing.",
  "This PowerPoint can't insert pictures (needs PowerPointApi 1.8) — inserted native shapes instead.":
    "This PowerPoint can't insert pictures (needs PowerPointApi 1.8) — inserted native shapes instead.",
  "Couldn't rasterise the chart — inserted native shapes instead.":
    "Couldn't rasterise the chart — inserted native shapes instead.",
  "That chart is {shapes} shapes — too many for PowerPoint on the web to draw onto this slide. It can go on a slide of its own as editable shapes, or stay on this one as a picture.":
    "That chart is {shapes} shapes — too many for PowerPoint on the web to draw onto this slide. It can go on a slide of its own as editable shapes, or stay on this one as a picture.",
  "That chart is {shapes} shapes — too many for PowerPoint on the web to draw, so it went in as a picture.":
    "That chart is {shapes} shapes — too many for PowerPoint on the web to draw, so it went in as a picture.",
  "You can still edit it in this pane. Turning it into native shapes needs the desktop app.":
    "You can still edit it in this pane. Turning it into native shapes needs the desktop app.",
  "That chart is {shapes} shapes — too many for PowerPoint on the web to draw, and it could not be turned into a picture either. Drawing it as shapes; if PowerPoint stops responding, that is why.":
    "That chart is {shapes} shapes — too many for PowerPoint on the web to draw, and it could not be turned into a picture either. Drawing it as shapes; if PowerPoint stops responding, that is why.",
  // Insert batch.
  "The JSON box holds an empty list.": "The JSON box holds an empty list.",
  "an untitled chart": "an untitled chart",
  "Skipped 1 chart — {which}.": "Skipped 1 chart — {which}.",
  "Skipped {n} charts — {which}.": "Skipped {n} charts — {which}.",
  "; and {more} more": "; and {more} more",
  ", and {more} more": ", and {more} more",
  "Nothing inserted.": "Nothing inserted.",
  "Nothing inserted — the agenda chapters box is empty. Put one chapter per line.":
    "Nothing inserted — the agenda chapters box is empty. Put one chapter per line.",
  "Nothing inserted — the {what} is empty, so there is nothing to draw.":
    "Nothing inserted — the {what} is empty, so there is nothing to draw.",
  "Nothing inserted — the table needs more shapes than a slide can hold. Use fewer rows or columns.":
    "Nothing inserted — the table needs more shapes than a slide can hold. Use fewer rows or columns.",
  "The table is taller than the slide, so its last rows are off it. Remove rows, or split the table over two slides.":
    "The table is taller than the slide, so its last rows are off it. Remove rows, or split the table over two slides.",
  "Nothing inserted — the table has too many columns to read side by side. Remove some, or transpose the sheet.":
    "Nothing inserted — the table has too many columns to read side by side. Remove some, or transpose the sheet.",
  "1 step's name is cut short. Shorten it, or use fewer steps.":
    "1 step's name is cut short. Shorten it, or use fewer steps.",
  "{n} steps' names are cut short. Shorten them, or use fewer steps.":
    "{n} steps' names are cut short. Shorten them, or use fewer steps.",
  "1 cell of the table is cut short or blank: its column is too narrow. Shorten the text, remove columns, or transpose the sheet.":
    "1 cell of the table is cut short or blank: its column is too narrow. Shorten the text, remove columns, or transpose the sheet.",
  "{n} cells of the table are cut short or blank: their columns are too narrow. Shorten the text, remove columns, or transpose the sheet.":
    "{n} cells of the table are cut short or blank: their columns are too narrow. Shorten the text, remove columns, or transpose the sheet.",
  // Same scale.
  "Too many chart shapes for one Same scale — select fewer charts and try again. Nothing was changed.":
    "Too many chart shapes for one Same scale — select fewer charts and try again. Nothing was changed.",
  "1 of the selected charts is too large to read with the others — select fewer charts and try again. Nothing was changed.":
    "1 of the selected charts is too large to read with the others — select fewer charts and try again. Nothing was changed.",
  "{n} of the selected charts are too large to read with the others — select fewer charts and try again. Nothing was changed.":
    "{n} of the selected charts are too large to read with the others — select fewer charts and try again. Nothing was changed.",
  "Same scale needs to see the whole deck first — {gap}. Try again once that is done; nothing was changed.":
    "Same scale needs to see the whole deck first — {gap}. Try again once that is done; nothing was changed.",
  "Same scale needs to see the whole deck first — {gap}. Select the charts that should share a scale and use Same scale (selection) instead; nothing was changed.":
    "Same scale needs to see the whole deck first — {gap}. Select the charts that should share a scale and use Same scale (selection) instead; nothing was changed.",
  "Same scale needs to see the whole deck first — {gap}. Try again; nothing was changed.":
    "Same scale needs to see the whole deck first — {gap}. Try again; nothing was changed.",
  "Same scale: PowerPoint would not redraw 1 chart — {which}.":
    "Same scale: PowerPoint would not redraw 1 chart — {which}.",
  "Same scale: PowerPoint would not redraw {n} charts — {which}.":
    "Same scale: PowerPoint would not redraw {n} charts — {which}.",
  "1 more was never reached — the deck is not on one scale.":
    "1 more was never reached — the deck is not on one scale.",
  "{missed} more were never reached — the deck is not on one scale.":
    "{missed} more were never reached — the deck is not on one scale.",
  "Same scale reached {n} of {total} charts — 1 is no longer on the slide, or PowerPoint would not answer for it. The deck is not on one scale; try again.":
    "Same scale reached {n} of {total} charts — 1 is no longer on the slide, or PowerPoint would not answer for it. The deck is not on one scale; try again.",
  "Same scale reached {n} of {total} charts — {missed} are no longer on the slide, or PowerPoint would not answer for them. The deck is not on one scale; try again.":
    "Same scale reached {n} of {total} charts — {missed} are no longer on the slide, or PowerPoint would not answer for them. The deck is not on one scale; try again.",
  "Skipped 1 chart it could not read — {which}.": "Skipped 1 chart it could not read — {which}.",
  "Skipped {n} charts it could not read — {which}.": "Skipped {n} charts it could not read — {which}.",
  "1 chart keeps its own scale: a Pareto, bump, radar, violin or candlestick chart, a combo whose lines have their own axis, or a table of sparklines, takes no part in Same scale.":
    "1 chart keeps its own scale: a Pareto, bump, radar, violin or candlestick chart, a combo whose lines have their own axis, or a table of sparklines, takes no part in Same scale.",
  "{n} charts keep their own scale: Pareto, bump, radar, violin and candlestick charts, combos whose lines have their own axis, and tables of sparklines, take no part in Same scale.":
    "{n} charts keep their own scale: Pareto, bump, radar, violin and candlestick charts, combos whose lines have their own axis, and tables of sparklines, take no part in Same scale.",
  "Skipped 1 chart it could not draw — {which}.": "Skipped 1 chart it could not draw — {which}.",
  "Skipped {n} charts it could not draw — {which}.": "Skipped {n} charts it could not draw — {which}.",
  "an unreadable chart": "an unreadable chart",
  // Explode.
  "Select an inserted chart first — Explode re-draws it as native shapes.":
    "Select an inserted chart first — Explode re-draws it as native shapes.",
  "Exploded to native shapes, but PowerPoint would not save the chart's settings onto them — it is no longer editable from the pane. Undo (Ctrl+Z) restores the picture.":
    "Exploded to native shapes, but PowerPoint would not save the chart's settings onto them — it is no longer editable from the pane. Undo (Ctrl+Z) restores the picture.",
  "Exploded to native shapes, but PowerPoint would not say where they landed, so the pane has lost track of them. Click the chart and press Edit it to carry on.":
    "Exploded to native shapes, but PowerPoint would not say where they landed, so the pane has lost track of them. Click the chart and press Edit it to carry on.",
  "Exploded to native shapes.": "Exploded to native shapes.",
  "The chart open in the pane was rescaled, but PowerPoint would not say where it landed, so the pane has lost track of it. Click the chart and press Edit it to carry on.":
    "The chart open in the pane was rescaled, but PowerPoint would not say where it landed, so the pane has lost track of it. Click the chart and press Edit it to carry on.",
  "Nothing to save — a deck style holds a palette, fonts and the negative and neutral colours, and the style in force has none of them.":
    "Nothing to save — a deck style holds a palette, fonts and the negative and neutral colours, and the style in force has none of them.",
  "Style saved into this deck — it travels with the file. A deck style cannot hold {keys}, so they are left out.":
    "Style saved into this deck — it travels with the file. A deck style cannot hold {keys}, so they are left out.",
  "This shape's SSF tag is not a chart this pane can open ({name}).":
    "This shape's SSF tag is not a chart this pane can open ({name}).",
  "Exploded to native shapes — press Update chart to change them on the slide.":
    "Exploded to native shapes — press Update chart to change them on the slide.",
  "Exploded to native shapes — edits now update them in place.":
    "Exploded to native shapes — edits now update them in place.",
  "Exploded to native shapes — the edit you made while it ran has not been applied yet. Press Update chart to apply it.":
    "Exploded to native shapes — the edit you made while it ran has not been applied yet. Press Update chart to apply it.",
  "Exploded to native shapes — the edit you made while it ran is being applied by Auto-update.":
    "Exploded to native shapes — the edit you made while it ran is being applied by Auto-update.",
  "This PowerPoint cannot draw {what} — that needs a newer Office (PowerPointApi 1.10) — so the chart stays a picture. Exploding it here would leave them out.":
    "This PowerPoint cannot draw {what} — that needs a newer Office (PowerPointApi 1.10) — so the chart stays a picture. Exploding it here would leave them out.",
  "That chart is {shapes} shapes — too many for PowerPoint on the web to draw, so it stays a picture. Open it in the desktop app to explode it, or make the chart simpler.":
    "That chart is {shapes} shapes — too many for PowerPoint on the web to draw, so it stays a picture. Open it in the desktop app to explode it, or make the chart simpler.",
  // Templates, style and the preview.
  "Replaced template “{name}”.": "Replaced template “{name}”.",
  "Saved template “{name}”.": "Saved template “{name}”.",
  "That template is not a chart this pane can open: {error}":
    "That template is not a chart this pane can open: {error}",
  "Couldn't save that template — this browser is not letting the pane store data ({error}).":
    "Couldn't save that template — this browser is not letting the pane store data ({error}).",
  "Couldn't delete that template — this browser is not letting the pane store data ({error}).":
    "Couldn't delete that template — this browser is not letting the pane store data ({error}).",
  "Could not read this deck's style — leaving yours in place. Try again.":
    "Could not read this deck's style — leaving yours in place. Try again.",
  "Could not render: {error}": "Could not render: {error}",
  "The axis scale you set is not used: this chart cannot be drawn on it.":
    "The axis scale you set is not used: this chart cannot be drawn on it.",
  "Listed more than once: {which}. The last value of each is drawn.":
    "Listed more than once: {which}. The last value of each is drawn.",
  "1 category matches no tile of the map and is not drawn: {which}.":
    "1 category matches no tile of the map and is not drawn: {which}.",
  "{n} categories match no tile of the map and are not drawn: {which}.":
    "{n} categories match no tile of the map and are not drawn: {which}.",
  'The row "{name}" is not drawn: a bump chart draws ranks, which have no error bars or target marks. Rename it to draw it as a series.':
    'The row "{name}" is not drawn: a bump chart draws ranks, which have no error bars or target marks. Rename it to draw it as a series.',
  'The row "{name}" is drawn as error bars, not as a series. Rename it to draw it as a series.':
    'The row "{name}" is drawn as error bars, not as a series. Rename it to draw it as a series.',
  'The row "{name}" is drawn as target marks, not as a series. Rename it to draw it as a series.':
    'The row "{name}" is drawn as target marks, not as a series. Rename it to draw it as a series.',
  'The row "{name}" is not drawn: the band takes the first row of that name. Rename it to draw it as a series.':
    'The row "{name}" is not drawn: the band takes the first row of that name. Rename it to draw it as a series.',
  'The row "{name}" is not drawn: a plain line chart (no slope, bump or sparkline) shades a band from a "Band low" and a "Band high" row. Rename it to draw it as a series.':
    'The row "{name}" is not drawn: a plain line chart (no slope, bump or sparkline) shades a band from a "Band low" and a "Band high" row. Rename it to draw it as a series.',
  "Exploded to native shapes, but PowerPoint would not save the chart's settings onto them — it is no longer editable from the pane.":
    "Exploded to native shapes, but PowerPoint would not save the chart's settings onto them — it is no longer editable from the pane.",
  "Redrawn, but PowerPoint would not save the chart's settings back onto it — it is no longer editable from the pane.":
    "Redrawn, but PowerPoint would not save the chart's settings back onto it — it is no longer editable from the pane.",
  "1 chart was rescaled, but PowerPoint would not save its settings back onto it — it is no longer editable from the pane.":
    "1 chart was rescaled, but PowerPoint would not save its settings back onto it — it is no longer editable from the pane.",
  "{n} charts were rescaled, but PowerPoint would not save their settings back onto them — they are no longer editable from the pane.":
    "{n} charts were rescaled, but PowerPoint would not save their settings back onto them — they are no longer editable from the pane.",
  "The old picture could not be removed — delete it by hand.":
    "The old picture could not be removed — delete it by hand.",
  "PowerPoint did not confirm the old picture was removed, so it may still be on the slide under the new shapes — check the slide.":
    "PowerPoint did not confirm the old picture was removed, so it may still be on the slide under the new shapes — check the slide.",
  "PowerPoint would not save the lists of some charts' shapes, so the next Update will leave their old shapes beside the new charts.":
    "PowerPoint would not save the lists of some charts' shapes, so the next Update will leave their old shapes beside the new charts.",
  "PowerPoint did not confirm the lists of some charts' shapes were saved, so the next Update may leave their old shapes beside the new charts.":
    "PowerPoint did not confirm the lists of some charts' shapes were saved, so the next Update may leave their old shapes beside the new charts.",
  "That link could not be read. It may have been cut short when it was copied.":
    "That link could not be read. It may have been cut short when it was copied.",
  "Theme unavailable": "Theme unavailable",
  // Insert-phase words (the {phase} fill above).
  "opening PowerPoint…": "opening PowerPoint…",
  "building shapes…": "building shapes…",
  "sending to PowerPoint…": "sending to PowerPoint…",
  "grouping…": "grouping…",
  done: "done",

  "1 row": "1 row",
  "{n} rows": "{n} rows",
  "1 category": "1 category",
  "{n} categories": "{n} categories",
  "1 column": "1 column",
  "{n} columns": "{n} columns",
  // Singular and plural pairs: `tn(count, one, many, params)` picks by the count, so a note never says "1 charts" or "(s)".
  // These two are the note about European numbers. A translator should keep the
  // two worked examples: they are what let a user check the reading at a glance
  // rather than take it on trust, and the digits carry that in any language.
  "Read as European numbers — 1.234 as 1234, 987,5 as 987.5. Rewrote 1 cell; edit it if it is wrong.":
    "Read as European numbers — 1.234 as 1234, 987,5 as 987.5. Rewrote 1 cell; edit it if it is wrong.",
  "Read as European numbers — 1.234 as 1234, 987,5 as 987.5. Rewrote {n} cells; edit any that are wrong.":
    "Read as European numbers — 1.234 as 1234, 987,5 as 987.5. Rewrote {n} cells; edit any that are wrong.",
  "1 chart went in, but PowerPoint would not save its settings onto it — it is not editable from the pane. Insert it again if you need to keep editing it.":
    "1 chart went in, but PowerPoint would not save its settings onto it — it is not editable from the pane. Insert it again if you need to keep editing it.",
  "{n} charts went in, but PowerPoint would not save their settings onto them — they are not editable from the pane. Insert them again if you need to keep editing them.":
    "{n} charts went in, but PowerPoint would not save their settings onto them — they are not editable from the pane. Insert them again if you need to keep editing them.",
  "The chart is on the slide as 1 loose shape, and PowerPoint would not save its settings onto it — the pane cannot re-open it. Delete it and insert the chart again.":
    "The chart is on the slide as 1 loose shape, and PowerPoint would not save its settings onto it — the pane cannot re-open it. Delete it and insert the chart again.",
  "The chart is on the slide as {n} loose shapes, and PowerPoint would not save its settings onto them — the pane cannot re-open it. Delete them and insert it again, or select them and group them by hand.":
    "The chart is on the slide as {n} loose shapes, and PowerPoint would not save its settings onto them — the pane cannot re-open it. Delete them and insert it again, or select them and group them by hand.",
  "Nothing was drawn for {n} charts — {first} and {second}.":
    "Nothing was drawn for {n} charts — {first} and {second}.",
  "1 has no values to draw": "1 has no values to draw",
  "{n} have no values to draw": "{n} have no values to draw",
  "1 is a scatter or bubble chart without rows named X and Y":
    "1 is a scatter or bubble chart without rows named X and Y",
  "1 is a candlestick chart without rows named Open, High, Low and Close":
    "1 is a candlestick chart without rows named Open, High, Low and Close",
  "{n} are candlestick charts without rows named Open, High, Low and Close":
    "{n} are candlestick charts without rows named Open, High, Low and Close",
  "Nothing was drawn for 1 chart — a candlestick chart needs rows named Open, High, Low and Close.":
    "Nothing was drawn for 1 chart — a candlestick chart needs rows named Open, High, Low and Close.",
  "Nothing was drawn for {n} charts — a candlestick chart needs rows named Open, High, Low and Close.":
    "Nothing was drawn for {n} charts — a candlestick chart needs rows named Open, High, Low and Close.",
  "{n} are scatter or bubble charts without rows named X and Y":
    "{n} are scatter or bubble charts without rows named X and Y",
  "Nothing was drawn for 1 chart — it has no values to draw.":
    "Nothing was drawn for 1 chart — it has no values to draw.",
  "Nothing was drawn for {n} charts — they have no values to draw.":
    "Nothing was drawn for {n} charts — they have no values to draw.",
  "Nothing was drawn for 1 chart — a scatter or bubble chart needs rows named X and Y.":
    "Nothing was drawn for 1 chart — a scatter or bubble chart needs rows named X and Y.",
  "Nothing was drawn for {n} charts — a scatter or bubble chart needs rows named X and Y.":
    "Nothing was drawn for {n} charts — a scatter or bubble chart needs rows named X and Y.",
  "1 chart went in, but PowerPoint would not save the list of its shapes — an Update of it leaves the old shapes beside the new chart.":
    "1 chart went in, but PowerPoint would not save the list of its shapes — an Update of it leaves the old shapes beside the new chart.",
  "{n} charts went in, but PowerPoint would not save the list of their shapes — an Update of them leaves the old shapes beside the new charts.":
    "{n} charts went in, but PowerPoint would not save the list of their shapes — an Update of them leaves the old shapes beside the new charts.",
  "Chart {which} went in as {shapes} loose shapes, and PowerPoint would not save its settings — it is not editable from the pane. Delete those shapes before inserting it again, or select them and group them by hand.":
    "Chart {which} went in as {shapes} loose shapes, and PowerPoint would not save its settings — it is not editable from the pane. Delete those shapes before inserting it again, or select them and group them by hand.",
  "Chart {which} went in as 1 loose shape, and PowerPoint would not save its settings — it is not editable from the pane. Delete that shape before inserting it again.":
    "Chart {which} went in as 1 loose shape, and PowerPoint would not save its settings — it is not editable from the pane. Delete that shape before inserting it again.",
  "Charts {which} went in as {shapes} loose shapes, and PowerPoint would not save their settings — they are not editable from the pane. Delete those shapes before inserting them again, or select them and group them by hand.":
    "Charts {which} went in as {shapes} loose shapes, and PowerPoint would not save their settings — they are not editable from the pane. Delete those shapes before inserting them again, or select them and group them by hand.",
  "1 chart went in, but PowerPoint would not group all of its shapes — some sit loose beside the chart.":
    "1 chart went in, but PowerPoint would not group all of its shapes — some sit loose beside the chart.",
  "{n} charts went in, but PowerPoint would not group all of their shapes — some sit loose beside the charts.":
    "{n} charts went in, but PowerPoint would not group all of their shapes — some sit loose beside the charts.",
  "1 chart went in, but PowerPoint did not confirm the list of its shapes was saved — an Update of it may leave the old shapes beside the new chart.":
    "1 chart went in, but PowerPoint did not confirm the list of its shapes was saved — an Update of it may leave the old shapes beside the new chart.",
  "{n} charts went in, but PowerPoint did not confirm the list of their shapes was saved — an Update of them may leave the old shapes beside the new charts.":
    "{n} charts went in, but PowerPoint did not confirm the list of their shapes was saved — an Update of them may leave the old shapes beside the new charts.",
  "1 chart went on the current slide because PowerPoint would not add a slide for it.":
    "1 chart went on the current slide because PowerPoint would not add a slide for it.",
  "{n} charts went on the current slide because PowerPoint would not add a slide for them.":
    "{n} charts went on the current slide because PowerPoint would not add a slide for them.",
  "1 chart went on the current slide because no slide of its own was found in the deck. If an empty slide was added for it, delete it.":
    "1 chart went on the current slide because no slide of its own was found in the deck. If an empty slide was added for it, delete it.",
  "{n} charts went on the current slide because no slides of their own were found in the deck. If empty slides were added for them, delete those.":
    "{n} charts went on the current slide because no slides of their own were found in the deck. If empty slides were added for them, delete those.",
  "1 chart was placed over what is there, as the slide has no free room. Drag it where you want it.":
    "1 chart was placed over what is there, as the slide has no free room. Drag it where you want it.",
  "{n} charts were placed over what is there, as the slide has no free room. Drag them where you want them.":
    "{n} charts were placed over what is there, as the slide has no free room. Drag them where you want them.",
  "1 skipped chart may have left an empty or half-drawn slide in the deck — delete it if so.":
    "1 skipped chart may have left an empty or half-drawn slide in the deck — delete it if so.",
  "{n} skipped charts may have left empty or half-drawn slides in the deck — delete them if so.":
    "{n} skipped charts may have left empty or half-drawn slides in the deck — delete them if so.",
  "Inserted {n} of 1 chart.": "Inserted {n} of 1 chart.",
  "1 chart was cut to what a chart holds ({maxSeries} series, {maxCategories} categories) — the rest of its data was left out.":
    "1 chart was cut to what a chart holds ({maxSeries} series, {maxCategories} categories) — the rest of its data was left out.",
  "{n} charts were cut to what a chart holds ({maxSeries} series, {maxCategories} categories) — the rest of their data was left out.":
    "{n} charts were cut to what a chart holds ({maxSeries} series, {maxCategories} categories) — the rest of their data was left out.",
  "Export current replaced what was in the JSON box.": "Export current replaced what was in the JSON box.",
  "Style exported — share the JSON as your corporate style file. It replaced what was in the JSON box.":
    "Style exported — share the JSON as your corporate style file. It replaced what was in the JSON box.",
  "Rescaled {n} of {total} charts.": "Rescaled {n} of {total} charts.",
  "Explode did not finish: the picture is no longer on the slide, and PowerPoint would not say what the slide holds. Press Undo (Ctrl+Z) to bring the picture back if the slide looks wrong, then check it.":
    "Explode did not finish: the picture is no longer on the slide, and PowerPoint would not say what the slide holds. Press Undo (Ctrl+Z) to bring the picture back if the slide looks wrong, then check it.",
  "Nothing was changed.": "Nothing was changed.",
  "Nothing was updated.": "Nothing was updated.",
  "{n} of {total} charts went in.": "{n} of {total} charts went in.",
  "Nothing was drawn — a Gantt chart needs rows named Start and End, or Milestone.":
    "Nothing was drawn — a Gantt chart needs rows named Start and End, or Milestone.",
  "Nothing to update — a Gantt chart needs rows named Start and End, or Milestone. The chart on the slide is unchanged.":
    "Nothing to update — a Gantt chart needs rows named Start and End, or Milestone. The chart on the slide is unchanged.",
  "Nothing to explode — a Gantt chart needs rows named Start and End, or Milestone.":
    "Nothing to explode — a Gantt chart needs rows named Start and End, or Milestone.",
  "1 is a Gantt chart without rows named Start and End, or Milestone":
    "1 is a Gantt chart without rows named Start and End, or Milestone",
  "{n} are Gantt charts without rows named Start and End, or Milestone":
    "{n} are Gantt charts without rows named Start and End, or Milestone",
  "Nothing was drawn for 1 chart — a Gantt chart needs rows named Start and End, or Milestone.":
    "Nothing was drawn for 1 chart — a Gantt chart needs rows named Start and End, or Milestone.",
  "Nothing was drawn for {n} charts — a Gantt chart needs rows named Start and End, or Milestone.":
    "Nothing was drawn for {n} charts — a Gantt chart needs rows named Start and End, or Milestone.",
  "Nothing was drawn — too few of the categories are codes of one map, such as DK, DE and FR.":
    "Nothing was drawn — too few of the categories are codes of one map, such as DK, DE and FR.",
  "Nothing to update — too few of the categories are codes of one map, such as DK, DE and FR. The chart on the slide is unchanged.":
    "Nothing to update — too few of the categories are codes of one map, such as DK, DE and FR. The chart on the slide is unchanged.",
  "Nothing to explode — too few of the categories are codes of one map, such as DK, DE and FR.":
    "Nothing to explode — too few of the categories are codes of one map, such as DK, DE and FR.",
  "Nothing was drawn for 1 chart — too few of the categories are codes of one map, such as DK, DE and FR.":
    "Nothing was drawn for 1 chart — too few of the categories are codes of one map, such as DK, DE and FR.",
  "Nothing was drawn for {n} charts — too few of the categories are codes of one map, such as DK, DE and FR.":
    "Nothing was drawn for {n} charts — too few of the categories are codes of one map, such as DK, DE and FR.",
  "1 is a tile map with too few codes of one map": "1 is a tile map with too few codes of one map",
  "{n} are tile maps with too few codes of one map": "{n} are tile maps with too few codes of one map",
  "{n} of 1 chart went in.": "{n} of 1 chart went in.",
  "This chart is too large for a link. Use Export current and share the JSON.":
    "This chart is too large for a link. Use Export current and share the JSON.",
  "That chart has more parts in it than any chart has, so it was not opened.":
    "That chart has more parts in it than any chart has, so it was not opened.",
  "Inserted {n} of {total} charts.": "Inserted {n} of {total} charts.",
  "Inserted 1 chart, on its own slide.": "Inserted 1 chart, on its own slide.",
  "Inserted {n} charts, one per slide.": "Inserted {n} charts, one per slide.",
  "Inserted the first {max} chapters — 1 more line was left out, as an agenda holds at most {max}.":
    "Inserted the first {max} chapters — 1 more line was left out, as an agenda holds at most {max}.",
  "Inserted the first {max} chapters — {n} more lines were left out, as an agenda holds at most {max}.":
    "Inserted the first {max} chapters — {n} more lines were left out, as an agenda holds at most {max}.",
  "Inserted the first {max} steps — 1 more was left out, as a process flow holds at most {max}.":
    "Inserted the first {max} steps — 1 more was left out, as a process flow holds at most {max}.",
  "Inserted the first {max} steps — {n} more were left out, as a process flow holds at most {max}.":
    "Inserted the first {max} steps — {n} more were left out, as a process flow holds at most {max}.",
  "The agenda slide for chapter {list} is missing some of its shapes, because PowerPoint did not keep everything it was sent. Delete the agenda slides and insert the agenda again.":
    "The agenda slide for chapter {list} is missing some of its shapes, because PowerPoint did not keep everything it was sent. Delete the agenda slides and insert the agenda again.",
  "The agenda slides for chapters {list} are missing some of their shapes, because PowerPoint did not keep everything it was sent. Delete the agenda slides and insert the agenda again.":
    "The agenda slides for chapters {list} are missing some of their shapes, because PowerPoint did not keep everything it was sent. Delete the agenda slides and insert the agenda again.",
  "{n} charts went in, but PowerPoint would not confirm their settings were saved — if the pane can't reopen them, Undo (Ctrl+Z) and insert them again.":
    "{n} charts went in, but PowerPoint would not confirm their settings were saved — if the pane can't reopen them, Undo (Ctrl+Z) and insert them again.",

  // Engine-injected chart label (threaded into the pure core via ChartConfig.labels.other).
  Other: "Other",

  // Sentences of the render layer (`src/render/said.ts`): errors, and what a deck scan missed.
  "PowerPoint would not say how many slides the deck has": "PowerPoint would not say how many slides the deck has",
  "{unread} of 1 slide would not answer": "{unread} of 1 slide would not answer",
  "{unread} of {n} slides would not answer": "{unread} of {n} slides would not answer",
  "1 slide answered with fewer shapes than it holds": "1 slide answered with fewer shapes than it holds",
  "{n} slides answered with fewer shapes than they hold": "{n} slides answered with fewer shapes than they hold",
  "1 shape would not say whether it is a chart": "1 shape would not say whether it is a chart",
  "{n} shapes would not say whether they are charts": "{n} shapes would not say whether they are charts",
  'slide {slide} "{title}"': 'slide {slide} "{title}"',
  "slide {slide}": "slide {slide}",
  "and {more} more": "and {more} more",
  "1 chart sits inside a group you made ({where}), which a deck-wide read cannot reach — ungroup it first":
    "1 chart sits inside a group you made ({where}), which a deck-wide read cannot reach — ungroup it first",
  "{n} charts were grouped by you ({where}), which a deck-wide read cannot reach — ungroup them first":
    "{n} charts were grouped by you ({where}), which a deck-wide read cannot reach — ungroup them first",
  "1 chart is too large to read with the others (a deck-wide read keeps at most {mb} MiB of chart settings and part lists), so it was left out":
    "1 chart is too large to read with the others (a deck-wide read keeps at most {mb} MiB of chart settings and part lists), so it was left out",
  "{n} charts are too large to read with the others (a deck-wide read keeps at most {mb} MiB of chart settings and part lists), so they were left out":
    "{n} charts are too large to read with the others (a deck-wide read keeps at most {mb} MiB of chart settings and part lists), so they were left out",
  "PowerPoint refused to add a slide to this deck. Check the deck for slides that were added, then try again.":
    "PowerPoint refused to add a slide to this deck. Check the deck for slides that were added, then try again.",
  "PowerPoint did not add a slide for this chart — the host dropped the add and every retry.":
    "PowerPoint did not add a slide for this chart — the host dropped the add and every retry.",
  "PowerPoint did not respond while {what} ({seconds}s)": "PowerPoint did not respond while {what} ({seconds}s)",
  "PowerPoint's slide list changed while the agenda slides were being added (another editor?), so they could not be told apart from the slides that appeared; none was drawn on.":
    "PowerPoint's slide list changed while the agenda slides were being added (another editor?), so they could not be told apart from the slides that appeared; none was drawn on.",
  "A slide of the agenda was deleted while it was being inserted.":
    "A slide of the agenda was deleted while it was being inserted.",
  "PowerPoint's slide positions moved while the agenda slides were being added (another editor?); none was drawn on.":
    "PowerPoint's slide positions moved while the agenda slides were being added (another editor?); none was drawn on.",
  "PowerPoint did not add the agenda slide — the host dropped it and every retry.":
    "PowerPoint did not add the agenda slide — the host dropped it and every retry.",
  "PowerPoint added {added} of {n} agenda slides — the host dropped the rest and every retry.":
    "PowerPoint added {added} of {n} agenda slides — the host dropped the rest and every retry.",
  "1 slide was already added to the deck and may still be there: check the deck.":
    "1 slide was already added to the deck and may still be there: check the deck.",
  "{n} slides were already added to the deck and may still be there: check the deck.":
    "{n} slides were already added to the deck and may still be there: check the deck.",
  "Up to 1 agenda slide was already added to the deck and could not be told apart from your own, so it was left in place.":
    "Up to 1 agenda slide was already added to the deck and could not be told apart from your own, so it was left in place.",
  "Up to {n} agenda slides were already added to the deck and could not be told apart from your own, so they were left in place.":
    "Up to {n} agenda slides were already added to the deck and could not be told apart from your own, so they were left in place.",
  "No shape from the failed draw remains on the slide.": "No shape from the failed draw remains on the slide.",
  "The partly drawn chart remains on the slide ({left} of its shapes could not be removed).":
    "The partly drawn chart remains on the slide ({left} of its shapes could not be removed).",
  "Up to {n} shapes from the failed draw remain on the slide (they could not be identified, so they were not removed).":
    "Up to {n} shapes from the failed draw remain on the slide (they could not be identified, so they were not removed).",
  "Part of SSF Charts ({what}) could not be loaded — either the connection dropped or SSF Charts was updated since this pane was opened. Close the pane and open it again — your slides are untouched.":
    "Part of SSF Charts ({what}) could not be loaded — either the connection dropped or SSF Charts was updated since this pane was opened. Close the pane and open it again — your slides are untouched.",
  "Could not read the selected chart's settings: PowerPoint would not give the tags of a selected shape. Try again.":
    "Could not read the selected chart's settings: PowerPoint would not give the tags of a selected shape. Try again.",
  "Could not read the selected chart's settings: PowerPoint did not answer for 1 selected shape. Try again.":
    "Could not read the selected chart's settings: PowerPoint did not answer for 1 selected shape. Try again.",
  "Could not read the selected chart's settings: PowerPoint did not answer for {n} selected shapes. Try again.":
    "Could not read the selected chart's settings: PowerPoint did not answer for {n} selected shapes. Try again.",
  "The selected chart is too large to read: its settings and tags would pass {mb} MiB. Delete the chart and insert it again.":
    "The selected chart is too large to read: its settings and tags would pass {mb} MiB. Delete the chart and insert it again.",
  "{n} charts are selected, and this works on one. Select one chart and try again.":
    "{n} charts are selected, and this works on one. Select one chart and try again.",
  "PowerPoint did not keep {missing} of the chart's shapes": "PowerPoint did not keep {missing} of the chart's shapes",
  "PowerPoint did not keep the new chart's group": "PowerPoint did not keep the new chart's group",
  "PowerPoint did not keep the new chart's settings": "PowerPoint did not keep the new chart's settings",
} as const;

/** Every translatable key. A language dictionary must cover all of these. */
export type StringKey = keyof typeof EN;

/**
 * Shipped languages, keyed by lower-case tag ("de", or "pt-br" for a regional one).
 * Empty today (English-only). Add `de: { …Record<StringKey> }` to localize; the type makes an incomplete dictionary a compile error.
 */
const DICTS: Record<string, Record<StringKey, string>> = {};

let activeDict: Record<StringKey, string> | undefined;

/** A language tag as the dictionaries are keyed: lower case, "-" for "_" ("pt_BR" -> "pt-br"). */
const normalizeTag = (tag: string): string => tag.trim().replace(/_/g, "-").toLowerCase();

/**
 * Register a language dictionary at runtime, keyed by its tag: "da", or a regional
 * one such as "pt-BR" that wins over "pt" for that region. A seam for
 * dynamically-loaded translations (and how the tests exercise the DOM sweep
 * without a language shipping). Still `Record<StringKey, string>`, so a caller
 * cannot register an incomplete dictionary.
 */
export function registerLanguage(code: string, dict: Record<StringKey, string>): void {
  DICTS[normalizeTag(code)] = dict;
}

/**
 * The dictionary for what the host reports, and the tag it is registered under.
 * Office says "nb-NO", "pt-BR", "zh-TW", not "da", so the full tag is tried first
 * (case-insensitive, "_" read as "-"), then each shorter prefix down to the primary
 * subtag; Norwegian is one language in two written forms, so "nb" and "nn" fall back
 * to a "no" dictionary and "no" to "nb" or "nn".
 */
function findDict(language: string | undefined): { tag: string; dict: Record<StringKey, string> } | undefined {
  const parts = normalizeTag(language ?? "").split("-");
  const tags: string[] = [];
  for (let n = parts.length; n > 0; n--) tags.push(parts.slice(0, n).join("-"));
  const norwegian = { nb: ["no"], nn: ["no"], no: ["nb", "nn"] }[parts[0]];
  if (norwegian) pushAll(tags, norwegian);
  for (const tag of tags) if (Object.prototype.hasOwnProperty.call(DICTS, tag)) return { tag, dict: DICTS[tag] };
  return undefined;
}

// Static markup elements whose direct text (and input placeholders) get re-skinned.
const LOCALIZE_SELECTOR =
  "h2, button, label, .banner, option, .tagline, figcaption, summary, .acc-title, .group-label, .fgroup-name, .no-type-result";

/**
 * Own-property lookup. These dictionaries are plain objects and the key is
 * arbitrary text — DOM content, or a status string — so "toString" reached
 * Object.prototype and returned a FUNCTION: a template named `toString` rendered
 * as "[object Undefined]", a placeholder named `valueOf` became
 * "function valueOf() { [native code] }", and t() threw outright once it tried
 * to interpolate into one.
 */
const lookup = (dict: Record<string, string> | undefined, key: string): string | undefined =>
  dict && Object.prototype.hasOwnProperty.call(dict, key) && typeof dict[key] === "string" ? dict[key] : undefined;

function translateTree(root: ParentNode, dict: Record<string, string>): void {
  for (const el of root.querySelectorAll<HTMLElement>(LOCALIZE_SELECTOR)) {
    // Only translate an element's direct text, so child inputs/spans survive.
    for (const child of el.childNodes) {
      if (child.nodeType === Node.TEXT_NODE) {
        const key = child.textContent?.trim();
        const hit = key ? lookup(dict, key) : undefined;
        // A function replacer: `hit` is text, and a string would read its "$&" and "$$" as replacement patterns.
        if (key && hit) child.textContent = child.textContent!.replace(key, () => hit);
      }
    }
  }
  for (const input of root.querySelectorAll<HTMLInputElement>("input[placeholder]")) {
    const p = input.placeholder.trim();
    const hit = lookup(dict, p);
    if (p && hit) input.placeholder = hit;
  }
}

/**
 * Translate visible UI text in place; a no-op for English / unsupported languages.
 * `<html lang>` is set to the language actually applied (the dictionary's tag, "en"
 * when none matched), so a screen reader and the browser's hyphenation and quote
 * rules follow the text and not the markup's default.
 */
export function localizePane(language: string | undefined): void {
  const found = findDict(language);
  activeDict = found?.dict;
  document.documentElement.lang = found?.tag ?? "en";
  if (activeDict) translateTree(document, activeDict);
}

/** Re-apply the active translation to a freshly-rendered subtree (gallery, format groups). */
export function localizeTree(root: ParentNode): void {
  if (activeDict) translateTree(root, activeDict);
}

/**
 * Translate a runtime string built in code (a status message) and fill any
 * `{placeholder}` from `params`. Falls back to the English catalogue, then to the
 * raw key, so callers can wrap unconditionally and dynamic text passes through.
 */
export function t(key: string, params?: Record<string, string | number>): string {
  let s: string = lookup(activeDict, key) ?? lookup(EN as unknown as Record<string, string>, key) ?? key;
  // The one place a keyboard shortcut is worded for the host: the catalogue says the PC's, a Mac's are the same keys with Cmd.
  if (onMac()) s = s.replace(/Ctrl\+Z\b/g, "Cmd+Z").replace(/Ctrl-click\b/g, "Cmd-click");
  // ONE PASS over the text, so a value that itself holds "{n}" (a chart's title) is not filled again by a later key.
  if (params)
    s = s.replace(/\{([^{}]*)\}/g, (whole, k: string) =>
      Object.prototype.hasOwnProperty.call(params, k) ? String(params[k]) : whole,
    );
  return s;
}

/**
 * Whether the pane runs on a Mac. Only Office's "PC" and "Mac" decide: PowerPoint for the web reports "OfficeOnline" whatever the
 * computer is, and anything else says nothing, so the browser's platform does ("MacIntel" on a Mac, and on an iPad that asks for the
 * desktop site; "iPad" and "iPhone" take Cmd too).
 */
function onMac(): boolean {
  const reported = (globalThis as { Office?: { context?: { platform?: unknown } } }).Office?.context?.platform;
  if (reported === "PC") return false;
  if (reported === "Mac") return true;
  return typeof navigator !== "undefined" && /^(Mac|iPad|iPhone|iPod)/i.test(navigator.platform ?? "");
}

/**
 * The catalogue key to say for a count: `one` when it is exactly 1, `many` for anything else (0 included, as English has it).
 *
 * A note says "1 chart went in" and "2 charts went in" through TWO catalogue keys, never "chart(s)" and never a key built from the
 * count: a key made at run time cannot be in the catalogue, and a language with other plural rules needs a whole sentence to turn
 * round, not a suffix. Both arguments are `StringKey`s, so a key that is not in `EN` does not compile. Put the literal 1 in the
 * singular text and `{n}` in the plural one.
 */
export function pluralKey(count: number, one: StringKey, many: StringKey): StringKey {
  return count === 1 ? one : many;
}

/** `t` for a sentence about a count: the singular key when `count` is 1, the plural one otherwise (see `pluralKey`), whose `{n}` is the count. */
export function tn(count: number, one: StringKey, many: StringKey, params?: Record<string, string | number>): string {
  return t(pluralKey(count, one, many), { n: count, ...params });
}

/** A text the render layer wrote (`scanGap`, an error's message) with its own sentences in the pane's language. */
export function inPaneLanguage(text: string): string {
  return activeDict ? eachSaid(text, t) : text;
}

/**
 * `errorText` for a message the person reads: the same line, with the sentences
 * the render layer can only write in English (`inPaneLanguage`, `NO_ERROR_DETAIL`) put through the
 * catalogue. Only those are translated; a host's own words pass through, and its `at=`, `code=` and `debugInfo=` parts are left out (see below).
 */
export function errorLine(err: unknown): string {
  return (
    errorText(err)
      .split(" | ")
      // THE TECHNICAL PARTS STAY OUT OF A NOTE. `errorText` prints the host's `at=`, `code=` and `debugInfo=` (its statements, which can
      // carry the chart's own text) for the trace and the round log, which read them. A person is shown the message and the sentences
      // the pane added after it; the technical text is in the trace of the same failure ("action failed").
      .filter((part) => !/^(at|code|debugInfo|stack)=/.test(part))
      .map((part) => (part === NO_ERROR_DETAIL || part === SCENE_TOO_LARGE ? t(part) : inPaneLanguage(part)))
      .join(" | ")
  );
}
