import type { ChartConfig, ChartStyle, Decorations } from "../types";
import { contrastInk, textWidth, type SceneNode, inkLines, maxLineInk } from "../scene";
import { clipToWidth } from "../elements";
import { authoredDecimals, formatPercent, resolveFormat, segmentLabel, shareDecimals } from "../format";
import { MIN_LABEL_FS, bandFontSize, firstSeriesValues, fitPlot, footnoteH, titleHeight, titleNode } from "./frame";
import type { LayoutResult } from "./column";
import { seriesColor } from "../style";
import { maxOf } from "../agg";

/** A stage's value label from `decorations.labelContent` (percent is the share of the first stage). */
function stageLabel(
  cfg: ChartConfig,
  decor: Decorations,
  fmt: ReturnType<typeof resolveFormat>,
  value: number,
  first: number,
  c: number,
): string {
  return segmentLabel(decor.labelContent ?? ["value"], {
    value,
    fraction: first > 0 ? value / first : null,
    series: cfg.data.series[0]?.name ?? "",
    category: cfg.data.categories[c] ?? "",
    fmt,
    percentDecimals: authoredDecimals(cfg.numberFormat),
  });
}

/**
 * Funnel chart: pipeline stages as horizontally centered bands whose width is proportional to the value (plain
 * rectangles, so it renders natively in every renderer). Between stages, a muted conversion label states the % of the
 * previous stage. Order the values ascending for a pyramid.
 */
export function layoutFunnel(cfg: ChartConfig, style: ChartStyle, decor: Decorations): LayoutResult {
  const { data } = cfg;
  const fs = style.fontSize;
  const n = data.categories.length;
  const { plot: values, raw } = firstSeriesValues(data, n);
  // `|| 1` guards only the all-zero funnel (0 / 0). A floor of 1 would also scale any funnel whose widest stage is
  // below 1 (conversion rates typed as 0.62 / 0.41 / 0.18) to a fraction of the plot: the width says "proportional to
  // the value", so the unit must not set how much of the plot it takes.
  const vMax = Math.max(0, maxOf(values)) || 1;
  const fmt = resolveFormat(values, cfg.numberFormat);

  const titleH = titleHeight(cfg, style);
  // Left gutter for stage names when category labels are on (default).
  const catW = decor.categoryAxis
    ? Math.min(cfg.width * 0.28, Math.max(0, maxOf(data.categories.map((c) => textWidth(c, fs)))) + 10)
    : 2;
  const plot = fitPlot(cfg, {
    x: catW,
    y: titleH + 2,
    w: cfg.width - catW - 4,
    h: cfg.height - titleH - 2 - footnoteH(cfg, style, decor) - 4,
  });
  // Room for the conversion label between bands. The BANDS are the chart and the gaps are chrome, so the gaps get at
  // most HALF the plot between them; below that the fixed `fs * 1.5` still wins, so nothing at an ordinary size
  // moves. Either way the cumulative pitch stays inside the plot.
  //
  // THE BAND'S OWN FLOOR COMES OUT OF THE GAP, not out of the plot: a `Math.max(1, ...)` floor RAISES a height, so with
  // many stages on a short chart the floored bands plus gaps would overrun the plot and draw the last stage below it.
  // Solving the gap against the floored band keeps the pitch inside the plot. Where even the hairlines do not fit
  // (more stages than the plot has points) the floor is abandoned rather than the stages: a sub-point band is a thin
  // line, a band past the foot of the chart is on the slide.
  const BAND_MIN = 1;
  const gapWant = Math.min(fs * 1.5, (plot.h * 0.5) / Math.max(1, n - 1));
  const gap = Math.max(0, Math.min(gapWant, (plot.h - n * BAND_MIN) / Math.max(1, n - 1)));
  // No floor of its own: the gap already leaves `BAND_MIN` per band wherever the plot can pay for it, and where it
  // cannot the bands go thinner rather than off the chart.
  const bandH = Math.max(0, plot.h - gap * (n - 1)) / Math.max(1, n);
  const cx = plot.x + plot.w / 2;

  // The BANDS are solved for the plot above, so they always fit; the LABELS escape the frame once the font outgrows
  // the chart. A label is centred in its band and its ink is about `f` tall, so past the band height the bottom row's
  // label hangs below the plot: the label shrinks to the band, a row's name and number the same size. A category name
  // too wide for the gutter (capped at 28% of the width) is cut to it, not every name shrunk to the widest one. At
  // any font that already fits, `labelFs` is `fs` and nothing moves. Below `MIN_LABEL_FS` the band cannot hold a
  // readable label and the whole set is dropped; the bands still show the shape.
  const labelFs = (() => {
    const f = Math.min(fs, bandH / (0.15 + maxLineInk(data.categories)));
    return f >= MIN_LABEL_FS ? f : 0;
  })();

  const nodes: SceneNode[] = [];
  const titleN = titleNode(cfg, style);
  if (titleN) nodes.push(titleN);

  const bandW = (v: number) => Math.max(2, (v / vMax) * plot.w);
  // With a hair to spare: a font solved to fill the band exactly can come back a last bit over it.
  const bandHolds = (em: number) => bandH + 1e-6 >= labelFs * em;
  const said = (c: number, d: Decorations) => {
    const text = stageLabel(cfg, d, fmt, raw[c] as number, values[0], c);
    const ink = textWidth(text, labelFs, true);
    const w = bandW(values[c]);
    return {
      text,
      w: ink + 6,
      inside: w >= ink + 8 && bandHolds(0.3 + inkLines(text)),
      outside: cx + w / 2 + 4 + ink + 6 <= cfg.width && bandHolds(0.15 + inkLines(text)),
    };
  };
  // The number is what the label is for: where the whole does not fit, the names go before a number is cut, on every
  // stage at once (a chart that named some stages and not others read as a mistake).
  const numbers = Array.isArray(decor.labelContent)
    ? decor.labelContent.filter((p) => p !== "category" && p !== "series")
    : [];
  const cramped = (c: number) => {
    const at = said(c, decor);
    return !at.inside && !at.outside;
  };
  const shown =
    numbers.length && labelFs > 0 && raw.some((v, c) => v !== null && cramped(c))
      ? { ...decor, labelContent: numbers }
      : decor;

  const columnTop: number[] = [];
  values.forEach((v, c) => {
    const y = plot.y + c * (bandH + gap);
    columnTop.push(y);
    const w = bandW(v);
    const fill = seriesColor(style, c, data.series[0]?.colors?.[c]);
    nodes.push({ kind: "rect", x: cx - w / 2, y, w, h: bandH, fill, name: `stage-${c}` });

    if (decor.categoryAxis && labelFs > 0) {
      nodes.push({
        kind: "text",
        x: 0,
        y: y + bandH / 2 - labelFs * 0.75,
        w: catW - 4,
        h: labelFs * 1.5,
        text: clipToWidth(data.categories[c], labelFs, catW - 4),
        fontSize: labelFs,
        color: style.text,
        align: "right",
        valign: "middle",
        name: `category-${c}`,
      });
    }
    // `raw[c]`, not `v`: `v` is the CLAMPED value, so a blank cell and a negative both reach here as 0. No value, no
    // label.
    if (decor.segmentLabels && labelFs > 0 && raw[c] !== null) {
      // Outside means to the RIGHT of the band, and the widest band already reaches the edge of the plot, so on a
      // large font there is no room out there. Then the label goes inside after all: the band with nothing beside it
      // is the WIDEST, which has the most room in it, and a cramped label on the bar beats a missing number.
      const at = said(c, shown);
      const { text: label, w: labelW } = at;
      const inside = at.inside || !at.outside;
      // A label of several lines that its band cannot hold is left out: drawn, it would run off the bar in white.
      if (label && (inkLines(label) === 1 || bandHolds(0.15 + inkLines(label))))
        nodes.push({
          kind: "text",
          x: inside ? cx - w / 2 : cx + w / 2 + 4,
          y: y + bandH / 2 - labelFs * 0.75,
          w: inside ? w : labelW,
          h: labelFs * 1.5,
          // Clipped to the band it sits in, as a long label content would print past both ends of the box.
          text: inside ? clipToWidth(label, labelFs, w, true) : label,
          fontSize: labelFs,
          bold: true,
          color: inside ? contrastInk(fill, style.background) : style.text,
          align: inside ? "center" : "left",
          valign: "middle",
          name: `stage-value-${c}`,
        });
    }
    // Conversion rate vs the previous stage, in the gap between bands. The marker follows the direction, so an
    // ascending (pyramid) funnel does not print "▾ 500.0%". A rate DERIVED from an unknown is unknown, and neither end
    // may be negative: `values` is the CLAMPED array, so a stage of -50 arrives as 0 and would print "▾ 0.0%". A
    // funnel stage is a count; the stage value still shows -50, which tells the user their sheet is wrong.
    if (c > 0 && values[c - 1] > 0 && raw[c] !== null && raw[c - 1] !== null && raw[c]! >= 0 && raw[c - 1]! >= 0) {
      const marker = v > values[c - 1] ? "▴ " : v < values[c - 1] ? "▾ " : "";
      // Bounded by the GAP it sits in: on a short frame `gap` collapses while the font does not, and the ink would
      // spill onto the `stage-value` of the bands either side. Dropped rather than floored when the gap cannot carry a
      // legible one: it is the secondary text by design.
      const convFs = bandFontSize(labelFs * 0.85, gap, 1.2);
      if (convFs <= 0) return;
      nodes.push({
        kind: "text",
        x: cx - 40,
        y: y - gap,
        w: 80,
        h: gap,
        text: `${marker}${formatPercent(v / values[c - 1], shareDecimals(v / values[c - 1], 1), false, cfg.numberFormat?.locale)}`,
        // Off the row font, not the chart font: the conversion rate is muted secondary text and must stay SMALLER than
        // the stage names beside it.
        fontSize: convFs,
        color: style.mutedText,
        align: "center",
        valign: "middle",
        name: `conversion-${c}`,
      });
    }
  });

  return {
    nodes,
    anchors: {
      categoryX: values.map(() => cx),
      categoryWidth: values.map(bandW),
      columnTop,
      columnValue: values,
      baselineY: plot.y + plot.h,
      plot,
    },
  };
}
