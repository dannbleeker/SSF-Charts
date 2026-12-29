import type { ChartStyle, Decorations } from "./types";
import { backgroundBehind, contrastRatio, lerpColor, zoneFill } from "./color";

/** Default series palette, a brand-neutral categorical set. Override it with ChartConfig.style.palette. */
export const PALETTE = [
  "#2a78d6", // blue
  "#1baf7a", // aqua
  "#eda100", // yellow
  "#008300", // green
  "#4a3aa7", // violet
  "#e34948", // red
  "#e87ba4", // magenta
  "#eb6834", // orange
];

/** Palette presets by name; "Default" is the set above. */
export const PALETTES: Record<string, string[]> = {
  Default: PALETTE,
  Blues: ["#0d366b", "#1c5cab", "#2a78d6", "#5598e7", "#86b6ef", "#b7d3f6", "#52514e", "#898781"],
  Warm: ["#b3541e", "#eb6834", "#eda100", "#e34948", "#8a6d3b", "#d5a021", "#52514e", "#898781"],
  Grayscale: ["#1a1a19", "#3d3d3b", "#5f5e5b", "#82817d", "#a5a49e", "#c3c2b7", "#dcdbd2", "#8a3ffc"],
};

/** The least contrast a total bar's grey, the axis and the small grey text have with the slide. */
const INK_CONTRAST = { neutral: 1.5, axis: 1.5, mutedText: 3 } as const;

export const DEFAULT_STYLE: ChartStyle = {
  fontFamily: "Segoe UI, Arial, sans-serif",
  fontSize: 10,
  palette: PALETTE,
  text: "#0b0b0b",
  mutedText: "#52514e",
  axis: "#a5a49e",
  gridline: "#e1e0d9",
  negative: "#e34948",
  neutral: "#898781",
  background: "#ffffff",
};

/**
 * The style a layout is handed: the defaults under the chart's own `style`, with `background` resolved by `backgroundBehind`
 * so every spelling of "no canvas" reads alike. The canvas paint is not read from this style.
 */
export function resolveStyle(over?: Partial<ChartStyle>): ChartStyle {
  const style: ChartStyle = { ...DEFAULT_STYLE, ...over };
  style.background = backgroundBehind(style.background, style.text);
  // The default greys are hard to see on a mid-grey slide, and the gridline on any light one. An ink the chart names itself is kept.
  const to = contrastRatio("#ffffff", style.background) > 5 ? "#ffffff" : "#000000";
  for (const ink of ["neutral", "axis", "mutedText"] as const)
    if (!over?.[ink])
      for (let t = 0.45; t < 1 && contrastRatio(style[ink], style.background) < INK_CONTRAST[ink]; t += 0.1)
        style[ink] = lerpColor(DEFAULT_STYLE[ink], to, t);
  if (!over?.gridline) style.gridline = zoneFill(style.background, DEFAULT_STYLE.gridline);
  return style;
}

export const DEFAULT_DECOR: Decorations = {
  segmentLabels: true,
  seriesLabels: true,
  totals: false,
  categoryAxis: true,
  valueAxis: false,
  gridlines: false,
};

/**
 * The colour a series is painted: its override, else its palette slot. It goes through `paletteColor` so an empty palette
 * gives the fallback grey, not an `undefined` fill.
 */
export function seriesColor(style: ChartStyle, index: number, override?: string | null): string {
  return override ?? paletteColor(style.palette, index);
}

/** Wraps `index` into `palette` by its actual length; an empty palette gives grey. */
export function paletteColor(palette: string[], index: number): string {
  const n = palette.length;
  return n ? palette[((index % n) + n) % n] : "#888888";
}
