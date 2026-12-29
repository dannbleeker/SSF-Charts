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
import {
  noteAboutBox,
  noteAboutBoxUntilEdit,
  putInJsonBox,
  readJsonBox,
  showInJsonBox,
  wireJsonBoxInput,
} from "./json-box";
import { note } from "./status";

/** Getting a chart out of the pane and a config into it without PowerPoint: download as SVG or PNG, the shareable link, and the JSON box's export/import. */

/**
 * The hash that carries a shareable chart link. The config rides in the URL hash (base64 of the URL-encoded JSON, so it is UTF-8-safe)
 * and so never hits a server log; the hash is decoded on boot, reopening the exact chart in the pane.
 */
export const CONFIG_HASH = "#c=";

/**
 * The shape a chart config must have before the pane tries to read it, said in plain words: valid JSON that is not a chart (`null`,
 * `5`, `{}`, `"data": null`, `"categories": 5`) would otherwise reach `stateFromConfig` and come back as a JavaScript exception.
 * The three things every chart must have are checked first; anything subtler still falls to the generic note. Returns true when it
 * refused (and has said why), with nothing touched. `fromLink` words the refusal for a shared link, which has no JSON box to point at.
 */
export function refusedShape(parsed: unknown, one: unknown, fromLink = false): boolean {
  const refusal = shapeRefusal(parsed, one, fromLink);
  if (!refusal) return false;
  noteAboutBoxUntilEdit(refusal.text, "err", refusal.params);
  return true;
}

/** Build the scene a download is made from, or say why there is none and return null (the same sentence the preview shows). */
function sceneForDownload(cfg: ChartConfig): Scene | null {
  try {
    return buildPaneScene(cfg);
  } catch (err) {
    if (err instanceof SceneTooLargeError) note(SCENE_TOO_LARGE, "err");
    else note("Could not render: {error}", "err", { error: err instanceof Error ? err.message : String(err) });
    return null;
  }
}

/** The longest link that is copied: a browser opens none over two million characters. */
const MAX_LINK_CHARS = 2_000_000;

/** Copy chart link: the chart of the pane, in the hash of the pane's own address. */
async function copyLink() {
  const json = JSON.stringify(currentConfig());
  // No query: Office adds ?_host_Info= (host, OS, version, language) and the ribbon ?tab=&el=; the chart is all in the hash.
  const link = location.origin + location.pathname + CONFIG_HASH + btoa(encodeURIComponent(json));
  if (link.length > MAX_LINK_CHARS) {
    note("This chart is too large for a link. Use Export current and share the JSON.", "err");
    return;
  }
  try {
    await navigator.clipboard.writeText(link);
    note("Shareable chart link copied to the clipboard.", "ok");
  } catch {
    // Clipboard blocked (no permission / not focused): take the person to the JSON box, link selected, to copy it by hand.
    const text = showInJsonBox(link)
      ? "Clipboard blocked, so the link replaced what was in the JSON box and is selected there: copy it from there."
      : "Clipboard blocked, so the link is selected in the JSON box: copy it from there.";
    note(text, "err");
    noteAboutBox(text);
  }
}

/** Wire the download, share-link and JSON buttons. Called once, at boot. */
export function wireExportIo(): void {
  wireJsonBoxInput();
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

  // PNG export: SVG does not render in email or chat, so the SAME preview SVG is rasterized through a canvas (capped, see
  // `rasterSize`). The SVG carries no foreignObject or external refs, so the canvas never tags as tainted and toBlob() is allowed.
  // A decode failure surfaces as an error note, not a silent no-op.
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

  $("copy-link").addEventListener("click", () => void copyLink());

  // --- JSON in / out ---

  $("json-export").addEventListener("click", () => {
    if (putInJsonBox(JSON.stringify(currentConfig(), null, 2))) {
      note("Export current replaced what was in the JSON box.", "none");
      noteAboutBox("Export current replaced what was in the JSON box.");
    }
  });

  $("json-import").addEventListener("click", () => {
    // TWO FAILURES, TWO MESSAGES: a syntax error and a config the pane cannot open (valid JSON such as
    // `{"kind":"clustered","data":null}`, which throws "Cannot read properties of null") must not both read as "Invalid JSON".
    let parsed: unknown;
    try {
      parsed = JSON.parse(readJsonBox());
    } catch (err) {
      noteAboutBoxUntilEdit("Invalid JSON: {error}", "err", {
        error: err instanceof Error ? err.message : String(err),
      });
      return;
    }
    const one = (Array.isArray(parsed) ? parsed[0] : parsed) as ChartConfig;
    if (refusedShape(parsed, one)) return;
    try {
      // A config cut to what the sheet mounts has said so already (applyConfig), and that is the note to keep.
      const clipped = applyConfig({ ...DEFAULT_SIZE, ...one }, null);
      if (clipped) return;
      if (Array.isArray(parsed) && parsed.length > 1)
        note('Loaded chart 1 of {total} — use "Insert batch" for all.', "ok", { total: parsed.length });
      else note("Chart config loaded.", "ok");
    } catch (err) {
      // The JSON parsed; the chart it describes is not one this pane can open.
      noteAboutBoxUntilEdit("That is valid JSON, but not a chart this pane can open: {error}", "err", {
        error: err instanceof Error ? err.message : String(err),
      });
    }
  });
}
