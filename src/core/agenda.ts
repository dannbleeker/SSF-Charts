import type { ChartStyle } from "./types";
import type { Scene, SceneNode } from "./scene";
import { finiteNodes, textWidth } from "./scene";
import { clipToWidth } from "./elements";
import { clampDim, dropPaletteThatIsNoList } from "./chart";
import { contrastRatio, zoneFill } from "./color";
import { resolveStyle } from "./style";

/** Standard 16:9 slide in points. */
export const SLIDE = { width: 960, height: 540 };

/**
 * The most chapters an agenda holds. The list is one slide-high column: each row is
 * `0.62 * 540 / n` points tall and its font 0.42 of that, so at 16 rows the font is 8.79pt (about 9pt),
 * the floor the layout shrinks long titles to (20 rows is 7pt, 50 under 3pt). It is also the bound
 * on cost: the pane builds one scene per chapter, each of n rows, so an unbounded list was n^2 nodes
 * (2000 chapters 8M nodes, 5000 a heap out-of-memory). Chapters past the cap are not drawn.
 */
export const AGENDA_MAX_CHAPTERS = 16;

export interface AgendaOptions {
  title?: string;
  /** Chapter to highlight (the slide's position in the deck); -1 = none (overview slide). */
  highlight?: number;
  width?: number;
  height?: number;
  /**
   * The slide's colours, for an agenda on a dark or branded deck: `text`, `mutedText`, `gridline`, `background` and
   * `palette` as in a chart's style, read as a chart reads them. Without it the agenda is drawn for a white slide.
   */
  style?: Partial<ChartStyle>;
}

/** The characters of a chapter or title that are measured: more than any slide's width holds, however long the text that was pasted. */
const MEASURED_CHARS = 2000;

/**
 * think-cell-style agenda (chapter) slide: the agenda list with the current
 * chapter highlighted and the others dimmed. One scene per chapter; insert
 * each before its section.
 */
export function buildAgendaScene(chapters: string[], opts: AgendaOptions = {}): Scene {
  // A `string[]` in the types is not an array in the object someone passed.
  // Exported from `src/index.ts`, so the caller may be anyone — and an agenda
  // with no chapters is an ordinary thing to ask for, not a crash. Same rule
  // and same reason as `buildProcessFlow`.
  const list: string[] = Array.isArray(chapters)
    ? chapters.slice(0, AGENDA_MAX_CHAPTERS).map((c) => String(c ?? "").slice(0, MEASURED_CHARS))
    : [];
  // The same clamp `buildChart` puts on a chart's dimensions, for the same
  // reason and from the same place — that function's own comment says one rule
  // in one place, and this was a third place without it. `??` catches only null
  // and undefined, so `{kind: "agenda", width: "wide"}` out of the skill's
  // caller JSON put a non-number into every arithmetic below: all seven nodes
  // came out with NaN coordinates, and they were emitted, because this is the
  // one scene builder in the repo that did not end with `finiteNodes`.
  //
  // In the SVG that is a visibly broken slide. In the pptx path it is what
  // `finiteNodes` exists to prevent — `x="Infinity"` is not an Int64 and
  // Microsoft's validator rejects the whole deck.
  const width = clampDim(opts.width, SLIDE.width);
  const height = clampDim(opts.height, SLIDE.height);
  const highlight = opts.highlight ?? -1;
  // As `buildChart` reads a caller's style: the palette that is no list is dropped, and the rest is laid over the defaults.
  const s = resolveStyle(dropPaletteThatIsNoList(opts.style));
  // Pale on a light slide (the literal, as it always was), a faint lift off a dark one.
  const bar = zoneFill(s.background, "#eaf2fc");
  // The accent, or the text's own colour where the accent does not stand out from the bar.
  const accent = contrastRatio(s.palette[0], bar) >= 3 ? s.palette[0] : s.text;

  const marginX = width * 0.09;
  const titleY = height * 0.09;
  const fsTitle = 28;
  // Under the title's rule, which on a very low slide stands lower than the list's usual place.
  const listY = Math.max(height * 0.28, titleY + fsTitle * 1.8 + 8);
  const rowH = Math.max(1, Math.min(46, (height * 0.62 - (listY - height * 0.28)) / Math.max(1, list.length)));
  // The chapter text starts after the number column (fs * 2.6) and its box ends
  // at width - marginX. The row font came from the chapter COUNT alone, so a
  // long title ran off the right edge of the slide — and neither PowerPoint
  // renderer wraps it. Shrink until the widest title fits, then ellipsize.
  const itemW = (f: number) => width - marginX * 2 - f * 2.6;
  let fs = Math.min(18, rowH * 0.42);
  // Every row is measured BOLD, whichever one is highlighted. The pane inserts
  // one slide per chapter, each with its own `highlight`, and measuring a row at
  // the weight THIS slide draws it gave each slide a different font. Three
  // chapters, one of them 72 characters: only the slide highlighting it shrank
  // (17.5pt against 18pt on its siblings); at 91 characters every slide shrank
  // and that one shrank further (15, 14, 15). A deck of section dividers whose
  // list resized, and shifted left by 2.6pt per point of shrink, as the
  // presenter paged through it. Bold is the widest a row ever gets, so fitting
  // every row at it gives every slide in the set — and the overview, which
  // highlights nothing — the same size, and the highlighted row still fits.
  const overflows = (f: number) => list.some((c) => textWidth(c, f, true) > itemW(f));
  while (fs > 9 && overflows(fs)) fs -= 0.5;

  // The slide title gets the rows' treatment, and for the same reason: it was
  // the one text node on the slide left at a fixed 28pt bold, so a title past
  // ~48 characters left its box and one past ~55 left the slide (a 59-character
  // title's ink ended at 1044.6 on a 960pt slide). Shrunk to half size, then
  // ellipsized, as the rows are. The rule below stays where it was.
  const titleW = width - marginX * 2;
  const title = String(opts.title ?? "Agenda").slice(0, MEASURED_CHARS);
  let titleFs = fsTitle;
  while (titleFs > fsTitle / 2 && textWidth(title, titleFs, true) > titleW) titleFs -= 0.5;

  const nodes: SceneNode[] = [
    {
      kind: "text",
      x: marginX,
      y: titleY,
      w: titleW,
      h: fsTitle * 1.5,
      text: clipToWidth(title, titleFs, titleW, true),
      fontSize: titleFs,
      bold: true,
      color: s.text,
      align: "left",
      valign: "top",
      name: "agenda-title",
    },
    {
      kind: "line",
      x1: marginX,
      y1: titleY + fsTitle * 1.8,
      x2: width - marginX,
      y2: titleY + fsTitle * 1.8,
      stroke: s.gridline,
      strokeWidth: 1,
      name: "agenda-rule",
    },
  ];

  list.forEach((chapter, i) => {
    const y = listY + i * rowH;
    const active = i === highlight;
    if (active) {
      nodes.push({
        kind: "rect",
        x: marginX - 10,
        y: y - rowH * 0.12,
        w: width - marginX * 2 + 20,
        h: rowH * 0.9,
        fill: bar,
        name: `agenda-hl-${i}`,
      });
    }
    nodes.push(
      {
        kind: "text",
        x: marginX,
        y,
        w: fs * 2.2,
        h: rowH * 0.7,
        text: String(i + 1),
        fontSize: fs,
        bold: true,
        color: active ? accent : s.mutedText,
        align: "left",
        valign: "middle",
        name: `agenda-num-${i}`,
      },
      {
        kind: "text",
        x: marginX + fs * 2.6,
        y,
        w: itemW(fs),
        h: rowH * 0.7,
        text: clipToWidth(chapter, fs, itemW(fs), active),
        fontSize: fs,
        bold: active,
        color: active ? s.text : s.mutedText,
        align: "left",
        valign: "middle",
        name: `agenda-item-${i}`,
      },
    );
  });

  // Unreachable today, and deliberately here anyway: with the clamp above there
  // is no route to a non-finite number in this function, so nothing is being
  // filtered. It is the contract EVERY scene builder follows, and the value of
  // that is a reader not having to re-derive per builder whether an
  // un-openable file can escape — which is the derivation this file got wrong.
  // If the clamp is ever weakened, the failure is a blank slide rather than a
  // deck PowerPoint refuses to open.
  return { width, height, nodes: finiteNodes(nodes) };
}
