import { DEFAULT_SIZE } from "../core/chart";
import { buildPaneScene } from "./guarded-build";
import type { ChartConfig } from "../core/types";
import type { Scene } from "../core/scene";
import { SCENE_TOO_LARGE, SceneTooLargeError } from "../render/scene-limit";
import { sceneToSvg } from "../render/svg";
import { applyConfig } from "./apply-config";
import { $ } from "./dom";
import { currentConfig } from "./pane-state";
import { canvasColor } from "./preview";
import { revokeDownloadUrlLater } from "./object-url";
import { rasterSize } from "./raster-size";
import { shapeRefusal } from "./config-check";
import { putInJsonBox, readJsonBox, showInJsonBox } from "./json-box";
import { dropNote, note, noteUntilEdit } from "./status";

/**
 * Getting a chart out of the pane and a config into it without PowerPoint:
 * download as SVG or PNG, the shareable link, and the JSON box's export/import.
 */

/**
 * Encode the current chart into a shareable deep link. The config rides in the
 * URL hash (base64 of the JSON) so it never hits a server log, and the hash is
 * decoded on boot — reopening the exact chart in the pane. Round-trips
 * are UTF-8-safe via encodeURIComponent before btoa.
 */
export const CONFIG_HASH = "#c=";

/**
 * THE SHAPE A CHART CONFIG MUST HAVE BEFORE THE PANE TRIES TO READ IT, said in plain words.
 *
 * Valid JSON that is not a chart (`null`, `5`, `{}`, `"data": null`, `"categories": 5`)
 * used to reach `stateFromConfig` and come back as the JavaScript exception that
 * tripped there: "Cannot read properties of undefined (reading 'series')". True, and
 * useless to the person who pasted it. The three things every chart must have are
 * checked first; anything subtler still falls to the generic note below.
 * Returns true when it refused (and has said why); nothing has been touched then. `fromLink` words the refusal for a shared
 * link ("That link does not hold a chart"), which has no JSON box to point at.
 */
export function refusedShape(parsed: unknown, one: unknown, fromLink = false): boolean {
  const refusal = shapeRefusal(parsed, one, fromLink);
  if (!refusal) return false;
  noteUntilEdit(refusal.text, "err", refusal.params);
  return true;
}

/**
 * Build the scene a download is made from, or say why there is none and return null.
 * A chart past the size bound used to throw out of the click handler: an uncaught exception,
 * no note for the person. The same sentence the preview shows is shown here.
 */
function sceneForDownload(cfg: ChartConfig): Scene | null {
  try {
    return buildPaneScene(cfg);
  } catch (err) {
    if (err instanceof SceneTooLargeError) note(SCENE_TOO_LARGE, "err");
    else note("Could not render: {error}", "err", { error: err instanceof Error ? err.message : String(err) });
    return null;
  }
}

/** Wire the download, share-link and JSON buttons. Called once, at boot. */
export function wireExportIo(): void {
  $("download").addEventListener("click", () => {
    const cfg = currentConfig();
    const scene = sceneForDownload(cfg);
    if (!scene) return;
    const svg = sceneToSvg(scene, { background: canvasColor(cfg) });
    const blob = new Blob([svg], { type: "image/svg+xml" });
    const a = document.createElement("a");
    a.href = URL.createObjectURL(blob);
    a.download = "ssf-charts.svg";
    a.click();
    revokeDownloadUrlLater(a.href);
  });

  /**
   * PNG export: the native-shapes output is the real deliverable, but SVG doesn't
   * render in email/chat, so a rasterized fallback earns its place. Rasterize the
   * SAME preview SVG through a canvas at 2× (capped, see `rasterSize`) for a crisp bitmap. The SVG carries no
   * foreignObject or external refs, so the canvas never tags as tainted and
   * toBlob() is allowed. Best-effort: a decode failure surfaces as an error note
   * rather than a silent no-op.
   */
  $("download-png").addEventListener("click", () => {
    const cfg = currentConfig();
    const scene = sceneForDownload(cfg);
    if (!scene) return;
    const svg = sceneToSvg(scene, { background: canvasColor(cfg) });
    const url = URL.createObjectURL(new Blob([svg], { type: "image/svg+xml" }));
    const img = new Image();
    img.onload = () => {
      try {
        const canvas = document.createElement("canvas");
        const size = rasterSize(scene);
        canvas.width = size.width;
        canvas.height = size.height;
        const ctx = canvas.getContext("2d");
        if (!ctx) throw new Error("no 2d canvas context");
        ctx.scale(size.scale, size.scale);
        ctx.drawImage(img, 0, 0, scene.width, scene.height);
        canvas.toBlob((png) => {
          if (!png) {
            note("Couldn't encode the PNG on this browser.", "err");
            return;
          }
          const a = document.createElement("a");
          a.href = URL.createObjectURL(png);
          a.download = "ssf-charts.png";
          a.click();
          revokeDownloadUrlLater(a.href);
        }, "image/png");
      } catch (err) {
        note("Couldn't render PNG: {error}", "err", { error: err instanceof Error ? err.message : String(err) });
      } finally {
        URL.revokeObjectURL(url);
      }
    };
    img.onerror = () => {
      URL.revokeObjectURL(url);
      note("Couldn't render the preview to PNG.", "err");
    };
    img.src = url;
  });

  /** The note a refused clipboard left about the link in the JSON box, while it still stands. */
  let linkNote = "";
  $("copy-link").addEventListener("click", async () => {
    const json = JSON.stringify(currentConfig());
    // No query: Office adds ?_host_Info= (host, OS, version, language) and the ribbon ?tab=&el=; the chart is all in the hash.
    const link = location.origin + location.pathname + CONFIG_HASH + btoa(encodeURIComponent(json));
    try {
      await navigator.clipboard.writeText(link);
      note("Shareable chart link copied to the clipboard.", "ok");
    } catch {
      // Clipboard blocked (no permission / not focused): take the person to the JSON box, link selected, to copy it by hand.
      const text = showInJsonBox(link)
        ? "Clipboard blocked, so the link replaced what was in the JSON box and is selected there: copy it from there."
        : "Clipboard blocked, so the link is selected in the JSON box: copy it from there.";
      note(text, "err");
      linkNote = text;
      // Typing in the box ends it: the link is no longer what is selected there.
      $("json-io").addEventListener("input", () => dropNote(text), { once: true });
    }
  });

  // --- Automation (JSON in / out, the open .ppttc idea) -------------------------

  $("json-export").addEventListener("click", () => {
    // Export rewrites the box, so "the link is selected in it" is no longer true.
    if (linkNote) dropNote(linkNote);
    linkNote = "";
    if (putInJsonBox(JSON.stringify(currentConfig(), null, 2)))
      note("Export replaced what was in the JSON box.", "none");
  });

  $("json-import").addEventListener("click", () => {
    /**
     * TWO FAILURES, TWO MESSAGES. One `try` covered both, so anything
     * `applyConfig` threw was reported as a SYNTAX error. Measured on configs
     * that are perfectly valid JSON:
     *
     *   {"kind":"clustered","data":null}
     *     -> Invalid JSON: Cannot read properties of null (reading 'series')
     *   {"kind":"clustered","data":{"categories":"A","series":"x"}}
     *     -> Invalid JSON: data.series.some is not a function
     *
     * That sends the user hunting a syntax error that is not there, in text any
     * validator will tell them is fine. `stateFromConfig`'s own comment records
     * this symptom ("palette.join is not a function") and `asArray` made the
     * common shapes survivable — it did not make the MESSAGE honest, and the
     * shapes it does not cover still arrive here.
     */
    let parsed: unknown;
    try {
      parsed = JSON.parse(readJsonBox());
    } catch (err) {
      noteUntilEdit("Invalid JSON: {error}", "err", { error: err instanceof Error ? err.message : String(err) });
      return;
    }
    const one = (Array.isArray(parsed) ? parsed[0] : parsed) as ChartConfig;
    if (refusedShape(parsed, one)) return;
    try {
      // A config cut to what the sheet mounts has said so already (applyConfig), and that is the note to keep.
      const clipped = applyConfig({ ...DEFAULT_SIZE, ...one }, null);
      if (clipped) return;
      if (Array.isArray(parsed))
        note('Loaded chart 1 of {total} — use "Insert batch" for all.', "ok", { total: parsed.length });
      else note("Chart config loaded.", "ok");
    } catch (err) {
      // The JSON parsed; the chart it describes is not one this pane can open.
      noteUntilEdit("That is valid JSON, but not a chart this pane can open: {error}", "err", {
        error: err instanceof Error ? err.message : String(err),
      });
    }
  });
}
