import type { ChartStyle } from "./types";
import type { Scene, SceneNode } from "./scene";
import { finiteNodes, textWidth } from "./scene";
import { clipToWidth } from "./elements";
import { authoredStyle } from "./authored-style";
import { oneLine } from "./authored-text";
import { clampDim } from "./chart";
import { contrastRatio, zoneFill } from "./color";
import { resolveStyle } from "./style";

/** Standard 16:9 slide in points. */
export const SLIDE = { width: 960, height: 540 };

/**
 * The most chapters an agenda holds. The list is one slide-high column, so at 16 rows the font is about 9pt, the floor the
 * layout shrinks long titles to. It also bounds cost: the pane builds one scene per chapter, each of n rows, so n chapters
 * cost n^2 nodes. Chapters past the cap are not drawn.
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

/** think-cell-style agenda (chapter) slide: the list with the current chapter highlighted and the others dimmed. One scene per chapter. */
export function buildAgendaScene(chapters: string[], opts: AgendaOptions = {}): Scene {
  // Exported, so the caller may pass a non-array; an agenda with no chapters is an ordinary request, not a crash.
  const list: string[] = Array.isArray(chapters)
    ? chapters.slice(0, AGENDA_MAX_CHAPTERS).map((c) => oneLine(c).slice(0, MEASURED_CHARS))
    : [];
  // The same clamp as `buildChart`: `??` catches only null and undefined, and a non-number width would put NaN in every
  // coordinate (`x="Infinity"` makes Microsoft's validator reject the whole deck).
  const width = clampDim(opts.width, SLIDE.width);
  const height = clampDim(opts.height, SLIDE.height);
  const highlight = opts.highlight ?? -1;
  // As `buildChart` reads a caller's style: the palette that is no list is dropped, and the rest is laid over the defaults.
  const s = resolveStyle(authoredStyle(opts.style));
  // Pale on a light slide (the literal on white), a faint lift off a dark one.
  const bar = zoneFill(s.background, "#eaf2fc");
  // The accent, or the text's own colour where the accent does not stand out from the bar.
  const accent = contrastRatio(s.palette[0], bar) >= 3 ? s.palette[0] : s.text;

  const marginX = width * 0.09;
  const titleY = height * 0.09;
  const fsTitle = 28;
  // Under the title's rule, which on a very low slide stands lower than the list's usual place.
  const listY = Math.max(height * 0.28, titleY + fsTitle * 1.8 + 8);
  const rowH = Math.max(1, Math.min(46, (height * 0.62 - (listY - height * 0.28)) / Math.max(1, list.length)));
  // The chapter text starts after the number column (fs * 2.6) and ends at width - marginX. Neither PowerPoint renderer
  // wraps it, so shrink until the widest title fits, then ellipsize.
  const itemW = (f: number) => width - marginX * 2 - f * 2.6;
  let fs = Math.min(18, rowH * 0.42);
  // Every row is measured BOLD, whichever one is highlighted: the pane inserts one slide per chapter, and measuring at each
  // slide's own weight gave the slides of one deck different font sizes. Bold is the widest a row gets, so every slide and
  // the overview get the same size.
  const overflows = (f: number) => list.some((c) => textWidth(c, f, true) > itemW(f));
  while (fs > 9 && overflows(fs)) fs -= 0.5;

  // The title is shrunk to half size, then ellipsized, as the rows are. The rule below stays where it is.
  const titleW = width - marginX * 2;
  const title = oneLine(opts.title ?? "Agenda").slice(0, MEASURED_CHARS);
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

  // Unreachable today, since the clamp above leaves no non-finite number. It keeps a weakened clamp from emitting a deck
  // PowerPoint refuses to open.
  const at = highlight >= 0 && highlight < list.length ? ` ${list[highlight]} is highlighted.` : "";
  return { width, height, desc: `Agenda: ${list.slice(0, 12).join(", ")}.${at}`, nodes: finiteNodes(nodes) };
}
