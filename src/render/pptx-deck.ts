/**
 * Build a real .pptx in the browser, so a whole deck can be handed to PowerPoint in ONE call.
 *
 * Every other path draws shape by shape through Office.js, which PowerPoint on the web handles badly: hundreds of queued
 * commands, and the host may drop an add, stall a sync past its timeout, or refuse a group at any of them (measured: a
 * 12-item demo run issued 19 slide adds, took 680 s and shipped duplicate slides). A file has one call to lose, with the
 * grouping and the config tag already in it.
 *
 * Painting is `skill/scripts/pptx-paint.mjs`, the node-to-pptxgenjs mapping the headless skill renderer also uses. What
 * this module adds is what pptxgenjs cannot express: a real `<p:grpSp>` per chart (one draggable object) and a
 * `POWERCHART_CONFIG` tag on it (re-editable), both injected into the zip afterwards (`ooxml.ts`).
 */
import { lazy } from "./lazy";
import { loadZipWriter } from "./zip-text";
import { arrowheadBox, annularSectorPoints, dashKind, segmentShape, symbolPreset } from "../core/geometry";
import type { Scene } from "../core/scene";
import { sceneFingerprint } from "../core/scene-diff";
import { IN, hexOr, makeAddNode } from "../../skill/scripts/pptx-paint.mjs";
import { injectGroupsAndTags, EMU_PER_POINT, type SlideDressing } from "./ooxml";

/** 16:9 at PowerPoint's default size, in inches — the skill renderer's deck. */
const DECK_SIZE = { w: 13.333, h: 7.5 };

/** One slide to generate. */
export interface DeckItem {
  scene: Scene;
  /** Slide title, carried into the slot tag so a repair pass can pair it up. */
  title?: string;
  /** Serialized ChartConfig — written as the group's `POWERCHART_CONFIG` tag. */
  configJson?: string;
  /** Item index, written as the slide's `POWERCHART_DEMO_SLOT` tag. */
  slot?: number;
  /** Run token, written alongside the slot — see `SlideDressing.run`. */
  run?: string;
  /**
   * Slide background. Omitted, it is the `style.background` of `configJson` —
   * the chart's own canvas colour, as the skill renderer paints it — and white
   * when the chart names none.
   */
  background?: string;
  /**
   * Where the chart's frame goes on the slide, in points. Omitted, the chart is centred. A swap that REPLACES a slide passes the frame
   * the chart had, so the chart stays where it was instead of landing in the middle.
   */
  at?: { left: number; top: number };
}

/**
 * The canvas colour a chart's own config asks for, if it asks for one. Read from the tag the slide is about to carry, so
 * no caller can forget it: a dark-styled chart inks for a dark canvas and the scene has no backdrop rect, so on a white
 * slide its text came out about 1.1:1. Unreadable config reads as "none": the tag is written verbatim and a deck is not
 * worth losing over a colour.
 */
function backgroundOf(configJson: string | undefined): string | undefined {
  if (!configJson) return undefined;
  try {
    const background = (JSON.parse(configJson) as { style?: { background?: unknown } } | null)?.style?.background;
    return typeof background === "string" ? background : undefined;
  } catch {
    return undefined;
  }
}

/**
 * Render items to a base64 .pptx. pptxgenjs is loaded with a dynamic `import()` so its ~1 MB stays out of the pane's
 * first-load bundle.
 */
export async function buildDeckBase64(
  items: DeckItem[],
  /**
   * The slide size of the deck this file is going INTO, in points. Omitted, the generated deck is 16:9, which on a 4:3
   * presentation makes the host rescale every slide on insert (moving every chart) and puts the centring off before
   * that. A generated deck that agrees with its destination is one nothing rescales.
   */
  slideSizePt?: { width: number; height: number },
): Promise<{ base64: string; shapesPerSlide: number[] }> {
  const { default: PptxGen } = await lazy(() => import("pptxgenjs"), "the deck writer");
  const pres = new PptxGen();
  const size = slideSizePt ? { w: slideSizePt.width / 72, h: slideSizePt.height / 72 } : DECK_SIZE;
  pres.defineLayout({ name: "WIDE", width: size.w, height: size.h });
  pres.layout = "WIDE";
  // pptxgenjs stamps its own name as title, subject, author and company; a deck written here is ours.
  Object.assign(pres, { title: "SSF Charts", subject: "", author: "SSF Charts", company: "SSF Charts" });
  const addNode = makeAddNode({ dashKind, annularSectorPoints, symbolPreset, arrowheadBox, segmentShape });

  const dressing: SlideDressing[] = [];
  for (const item of items) {
    const slide = pres.addSlide();
    // `hexOr`, not `hex`: an unrecognised or zero-alpha background (in every spelling) must fall back to white, because
    // `hex`'s black is right for ink and catastrophic for paint (`layoutBackground` in src/core/color.ts lays the chart
    // out for a light canvas under all of them).
    slide.background = { color: hexOr(item.background ?? backgroundOf(item.configJson), "#ffffff") };
    // Centre the scene on the slide, the same arithmetic the skill renderer uses.
    const dx = item.at ? item.at.left * IN : (size.w - item.scene.width * IN) / 2;
    const dy = item.at ? item.at.top * IN : (size.h - item.scene.height * IN) / 2;
    for (const node of item.scene.nodes) addNode(slide, node, dx, dy);
    dressing.push({
      configJson: item.configJson,
      // The fingerprint of what this builder actually drew, from the scene whose nodes are written above. Only alongside
      // a config: a chart with no config is not re-editable (`SlideDressing.sceneTag`).
      sceneTag: item.configJson ? sceneFingerprint(item.scene) : undefined,
      slot: item.slot,
      title: item.title,
      run: item.run,
      // The chart's FRAME origin, in points (CHART_ORIGIN_TAG's units), so an edit anchors as for a drawn chart. Not the
      // group's box: the group is framed on its children's bounding box, which starts inside the frame for an untitled
      // chart or a mekko, and using it as the anchor made the first edit read the gap as a drag. The anchor is measured
      // from the group by `injectGroupsAndTags`.
      origin: item.configJson ? [dx / IN, dy / IN] : undefined,
      // The chart's text alternative; without it the group carries no `descr`.
      desc: item.scene.desc,
      altTitle: item.scene.title,
    });
  }

  await loadZipWriter();
  const base64 = (await pres.write({ outputType: "base64" })) as string;
  // Declare the exact size the layout was built for: pptxgenjs writes its own rounded EMU (13.333in is 305 EMU short of
  // 13 1/3).
  return injectGroupsAndTags(
    base64,
    dressing,
    slideSizePt
      ? { cx: Math.round(slideSizePt.width * EMU_PER_POINT), cy: Math.round(slideSizePt.height * EMU_PER_POINT) }
      : undefined,
  );
}
