/**
 * What the sweep holds every chart to. Each check reads the finished scene and
 * returns findings; `test/chart-sweep.test.ts` proves each one fires on a
 * planted defect.
 *
 * A finding is a reason to LOOK, not a verdict: some overlaps are decided
 * trades (CLAUDE.md names them). The `signature` groups findings of one shape,
 * so a thousand cases read as a dozen lines.
 *
 * `engine` is the built library: `buildChart` and `textWidth`, so ink is
 * measured with the metric the layouts fit with.
 */

const SLACK = 0.5;
/** A label's name with its numbers taken out: `label-2-3` and `label-0-1` are one shape. */
const family = (name) =>
  String(name ?? "?")
    .replace(/\d+/g, "#")
    .replace(/-[A-Z]{2}\b/, "-XX");
const isText = (n) => n.kind === "text" && String(n.text).trim() !== "";
/** Room enough that nothing has an excuse: a big frame at an ordinary font. */
export const isRoomy = (cfg) => cfg.width >= 640 && cfg.height >= 360 && (cfg.style?.fontSize ?? 10) <= 12;

/** The ink of a text node (not its box), as `test/frame-fit.test.ts` measures it. */
export function textInk(t, engine) {
  const lines = String(t.text).split(/\r\n|\r|\n/).length;
  const w = engine.textWidth(t.text, t.fontSize, t.bold);
  const x = t.align === "right" ? t.x + t.w - w : t.align === "center" ? t.x + (t.w - w) / 2 : t.x;
  const extra = (lines - 1) * t.fontSize * 1.2;
  const base =
    t.valign === "top"
      ? t.y + t.fontSize
      : t.valign === "bottom"
        ? t.y + t.h - t.fontSize * 0.25 - extra
        : t.y + t.h / 2 + t.fontSize * 0.36 - extra / 2;
  return { x0: x, y0: base - t.fontSize * 0.8, x1: x + w, y1: base + t.fontSize * 0.21 + extra };
}

const shared = (a, b) => ({
  w: Math.min(a.x1, b.x1) - Math.max(a.x0, b.x0),
  h: Math.min(a.y1, b.y1) - Math.max(a.y0, b.y0),
});
const area = (b) => Math.max(0, b.x1 - b.x0) * Math.max(0, b.y1 - b.y0);

function markBox(n) {
  if (n.kind === "rect" || n.kind === "chevron") return { x0: n.x, y0: n.y, x1: n.x + n.w, y1: n.y + n.h };
  if (n.kind === "line")
    return { x0: Math.min(n.x1, n.x2), y0: Math.min(n.y1, n.y2), x1: Math.max(n.x1, n.x2), y1: Math.max(n.y1, n.y2) };
  if (n.kind === "ellipse") return { x0: n.cx - n.rx, y0: n.cy - n.ry, x1: n.cx + n.rx, y1: n.cy + n.ry };
  if (n.kind === "symbol") return { x0: n.cx - n.size, y0: n.cy - n.size, x1: n.cx + n.size, y1: n.cy + n.size };
  if (n.kind === "polygon" && n.points.length) {
    const xs = n.points.map((p) => p.x);
    const ys = n.points.map((p) => p.y);
    return { x0: Math.min(...xs), y0: Math.min(...ys), x1: Math.max(...xs), y1: Math.max(...ys) };
  }
  return null;
}

const finding = (check, what, detail) => ({ check, signature: `${check}: ${what}`, detail });

/** Words no chart should print, and shapes no renderer can draw. */
function broken(scene) {
  const out = [];
  for (const n of scene.nodes) {
    if (isText(n) && /NaN|undefined|Infinity|\[object|\bnull\b/.test(n.text))
      out.push(finding("broken-text", family(n.name), `${n.name} prints "${n.text}"`));
    if ((n.kind === "rect" || n.kind === "chevron") && (n.w < -SLACK || n.h < -SLACK))
      out.push(finding("negative-size", family(n.name), `${n.name} is ${n.w.toFixed(1)}x${n.h.toFixed(1)}`));
  }
  return out;
}

function outside(scene, engine) {
  const out = [];
  for (const n of scene.nodes) {
    const b = isText(n) ? textInk(n, engine) : markBox(n);
    if (!b) continue;
    const over = Math.max(-b.x0, -b.y0, b.x1 - scene.width, b.y1 - scene.height);
    if (over > SLACK) out.push(finding("outside-frame", family(n.name), `${n.name} is ${over.toFixed(1)}pt outside`));
  }
  return out;
}

function overlaps(texts, boxes) {
  const out = [];
  for (let i = 0; i < texts.length; i++)
    for (let j = i + 1; j < texts.length; j++) {
      const s = shared(boxes[i], boxes[j]);
      // More than a graze: a touch of a point is inside the width estimate's own error.
      if (s.w > 1.5 && s.h > 1.5) {
        const pair = [family(texts[i].name), family(texts[j].name)].sort().join(" over ");
        out.push(
          finding(
            "text-overlap",
            pair,
            `${texts[i].name} "${texts[i].text}" and ${texts[j].name} "${texts[j].text}" share ${s.w.toFixed(1)}x${s.h.toFixed(1)}pt`,
          ),
        );
      }
    }
  return out;
}

const luminance = (hex) => {
  const m = /^#?([0-9a-f]{6})$/i.exec(String(hex));
  if (!m) return null;
  const [r, g, b] = [0, 2, 4].map((i) => {
    const s = parseInt(m[1].slice(i, i + 2), 16) / 255;
    return s <= 0.03928 ? s / 12.92 : ((s + 0.055) / 1.055) ** 2.4;
  });
  return 0.2126 * r + 0.7152 * g + 0.0722 * b;
};
export const contrast = (a, b) => {
  const [x, y] = [luminance(a), luminance(b)];
  if (x == null || y == null) return null;
  return (Math.max(x, y) + 0.05) / (Math.min(x, y) + 0.05);
};

/** A label painted over by a later opaque box, or printed in ink close to the fill under it. */
function unreadable(scene, engine) {
  const out = [];
  scene.nodes.forEach((t, i) => {
    if (!isText(t)) return;
    const ink = textInk(t, engine);
    for (const n of scene.nodes.slice(i + 1)) {
      if (n.kind !== "rect" || n.pattern || luminance(n.fill) == null) continue;
      const s = shared(ink, markBox(n));
      if (s.w > 0 && s.h > 0 && s.w * s.h > 0.4 * area(ink))
        out.push(
          finding(
            "covered",
            `${family(n.name)} over ${family(t.name)}`,
            `${n.name} is drawn over ${t.name} "${t.text}"`,
          ),
        );
    }
    const cx = (ink.x0 + ink.x1) / 2;
    const cy = (ink.y0 + ink.y1) / 2;
    const under = scene.nodes
      .slice(0, i)
      .filter((n) => n.kind === "rect" && n.pattern === undefined && luminance(n.fill) != null)
      .reverse()
      .find((n) => cx > n.x && cx < n.x + n.w && cy > n.y && cy < n.y + n.h);
    if (!under) return;
    const c = contrast(t.color, under.fill);
    if (c != null && c < 2)
      out.push(
        finding(
          "low-contrast",
          `${family(t.name)} on ${family(under.name)}`,
          `"${t.text}" is ${t.color} on ${under.fill} (${c.toFixed(1)}:1)`,
        ),
      );
  });
  return out;
}

/** Whether the segment p-q enters the box. */
function crosses(line, b) {
  let t0 = 0;
  let t1 = 1;
  const dx = line.x2 - line.x1;
  const dy = line.y2 - line.y1;
  for (const [p, q] of [
    [-dx, line.x1 - b.x0],
    [dx, b.x1 - line.x1],
    [-dy, line.y1 - b.y0],
    [dy, b.y1 - line.y1],
  ]) {
    if (p === 0) {
      if (q < 0) return false;
    } else if (p < 0) t0 = Math.max(t0, q / p);
    else t1 = Math.min(t1, q / p);
  }
  return t0 < t1;
}

/** A line of data or decoration drawn through the middle of a number. Gridlines and axes are chrome and not asked. */
function struck(scene, engine) {
  const lines = scene.nodes.filter(
    (n) =>
      n.kind === "line" &&
      !/grid|baseline|axis|tick|leader|connector|-bridge-|whisker|stem|web|spoke|break/i.test(n.name ?? ""),
  );
  const out = [];
  for (const t of scene.nodes) {
    if (!isText(t) || !/\d/.test(t.text)) continue;
    const ink = textInk(t, engine);
    const dx = (ink.x1 - ink.x0) * 0.2;
    const dy = (ink.y1 - ink.y0) * 0.25;
    const core = { x0: ink.x0 + dx, y0: ink.y0 + dy, x1: ink.x1 - dx, y1: ink.y1 - dy };
    const line = lines.find((l) => crosses(l, core));
    if (line)
      out.push(
        finding(
          "line-through-number",
          `${family(line.name)} through ${family(t.name)}`,
          `${line.name} crosses ${t.name} "${t.text}"`,
        ),
      );
  }
  return out;
}

const num = (text) => {
  const m = /^[+\-−]?\d{1,3}(,\d{3})*(\.\d+)?%?$|^[+\-−]?\d+(\.\d+)?%?$/.exec(String(text).trim());
  if (!m) return null;
  const s = String(text).trim().replace(/[,%+]/g, "").replace("−", "-");
  return { value: Number(s), places: (s.split(".")[1] ?? "").length };
};
/** Whether the printed number is one of `expected`, to the places it prints. */
const isOneOf = (printed, expected) =>
  expected.some((e) => Math.abs(Math.abs(e) - Math.abs(printed.value)) <= 0.5 * 10 ** -printed.places + 1e-9);

/** Options after which a printed number is no longer a cell or a sum of cells. */
const REWORKS = ["otherBucket", "pareto", "multiples", "combo", "logScale", "numberFormat"];
const cells = (s) => s.values.filter((v) => v != null);

/** Every number the chart prints is one the data holds. Compared as numbers, so no formatter is trusted. */
function wrongNumbers(cfg, scene) {
  if (REWORKS.some((k) => cfg[k] !== undefined) || cfg.decorations?.labelContent) return [];
  const out = [];
  const series = cfg.data.series.filter((s) => s.type !== "line" && s.type !== "marker");
  const values = cfg.data.series.flatMap(cells);
  // A mekko is areas of a whole: a negative cell draws nothing and is in no sum.
  const counted = (v) => (cfg.kind === "mekko" ? Math.max(0, v ?? 0) : (v ?? 0));
  const columns = cfg.data.categories.map((_, c) => series.reduce((a, s) => a + counted(s.values[c]), 0));
  const check = (re, expectedFor, what) => {
    for (const n of scene.nodes) {
      const m = isText(n) && re.exec(n.name ?? "");
      if (!m) continue;
      const printed = num(n.text);
      if (!printed) continue;
      const expected = expectedFor(m, printed, n);
      if (expected.length && !isOneOf(printed, expected))
        out.push(
          finding(
            "wrong-number",
            `${cfg.kind} ${what}`,
            `${n.name} prints "${n.text}", data says ${expected.slice(0, 6).map((e) => +e.toFixed(3))}`,
          ),
        );
    }
  };
  // A 100% column is measured against its positive cells (its `hundredPercent` cell where it has one), and against
  // the negative ones only where it has no positive cell at all.
  const percentOfColumn = (s) =>
    cfg.data.categories.map((_, c) => {
      const over = series.reduce((a, x) => a + Math.max(0, x.values[c] ?? 0), 0);
      const under = series.reduce((a, x) => a + Math.max(0, -(x.values[c] ?? 0)), 0);
      const whole = cfg.data.hundredPercent?.[c] || over || under;
      return whole ? (100 * (s.values[c] ?? 0)) / whole : 0;
    });
  if (["stacked", "clustered", "stacked100", "mekko", "line", "area", "combo"].includes(cfg.kind)) {
    check(
      /^label-(\d+)-(\d+)$/,
      (m, printed, n) => {
        const s = cfg.data.series[+m[1]];
        if (!s) return [];
        return String(n.text).trim().endsWith("%") ? percentOfColumn(s) : cells(s);
      },
      "segment label",
    );
    if (cfg.kind !== "stacked100") check(/^total-(\d+)$/, () => columns, "column total");
    check(/^grand-total/, () => [columns.reduce((a, b) => a + b, 0)], "grand total");
  }
  if (cfg.kind === "heatmap") {
    check(/^cell-label-/, () => values, "cell label");
    if (!cfg.heatmap) {
      check(/^legend-min$/, () => [Math.min(...values)], "legend minimum");
      check(/^legend-max$/, () => [Math.max(...values)], "legend maximum");
    }
  }
  if (cfg.kind === "tilemap")
    check(
      /^tile-value-([A-Z]+)/,
      (m) => {
        const c = cfg.data.categories.indexOf(m[1]);
        const v = cfg.data.series[0].values[c];
        return c < 0 || v == null ? [] : [v];
      },
      "tile value",
    );
  if (cfg.kind === "treemap") check(/^tile-\d+-value$/, () => values, "tile value");
  if (cfg.kind === "funnel") check(/^stage-value-/, () => values, "stage value");
  if (cfg.kind === "doughnut")
    check(/^hole-label$/, () => [values.filter((v) => v > 0).reduce((a, b) => a + b, 0)], "hole total");
  if (cfg.kind === "waterfall") {
    let running = 0;
    const sums = cfg.data.series[0].values.map((v) => (running += v ?? 0));
    check(/^label-(\d+)$/, () => [...values, ...sums], "bar label");
  }
  return out;
}

const COLUMNS = ["stacked", "clustered", "stacked100", "mekko"];

/** On a big chart with a handful of ordinary numbers and short names, nothing may be missing or cut. */
function missing(cfg, scene, drawn) {
  if (!isRoomy(cfg) || drawn.profile !== "ordinary" || drawn.longNames) return [];
  const { categories, series } = cfg.data;
  if (categories.length > 6 || series.length > 4) return [];
  const out = [];
  const texts = scene.nodes.filter(isText);
  for (const t of texts)
    if (t.text.includes("…") && !/callout|footnote/.test(t.name ?? ""))
      out.push(
        finding(
          "cut-with-room",
          `${cfg.kind} ${family(t.name)}`,
          `${t.name} reads "${t.text}" at ${cfg.width}x${cfg.height}`,
        ),
      );
  if (cfg.multiples || cfg.decorations?.sparkline) return out;
  const all = texts.map((t) => t.text).join("\n");
  const named = [...COLUMNS, "line", "area", "waterfall", "butterfly", "funnel", "gantt", "heatmap"];
  if (named.includes(cfg.kind) && cfg.decorations?.categoryAxis !== false)
    for (const c of categories)
      if (!all.includes(c.split("|")[0].trim()))
        out.push(finding("name-missing", `${cfg.kind} category name`, `"${c}" is nowhere on the chart`));
  // Pareto keeps only the first series, by design.
  if (cfg.otherBucket || cfg.pareto || cfg.decorations?.barStyle) return out;
  if (
    COLUMNS.includes(cfg.kind) &&
    !cfg.decorations?.labelContent &&
    !cfg.axisBreak &&
    !cfg.scale &&
    cfg.decorations?.segmentLabels !== false
  )
    series.forEach((s, i) => {
      const labels = scene.nodes.filter((n) => isText(n) && new RegExp(`^label-${i}-\\d+$`).test(n.name ?? "")).length;
      const owed = cells(s).filter((v) => v !== 0).length;
      // A mekko's narrow column is narrow whatever the frame.
      if (labels < owed && cfg.kind !== "mekko" && (cfg.overlap ?? 0) <= 0)
        out.push(
          finding("value-missing", `${cfg.kind} segment label`, `series ${i}: ${labels} labels for ${owed} values`),
        );
    });
  return out;
}

const CHROME = /axis|tick|grid|size-legend/;
const labels = (scene) => scene.nodes.filter((n) => isText(n) && !CHROME.test(n.name ?? ""));

/**
 * A label drawn at one size and not on a bigger one: growing a chart may not take anything away. A label that moved
 * into another (a number folded into its caption) is still there, so the words are asked and not only the name.
 */
function lostOnGrow(cfg, scene, engine) {
  if (cfg.multiples) return [];
  const grown = engine.buildChart({ ...cfg, width: cfg.width * 1.25, height: cfg.height * 1.25 });
  const big = labels(grown);
  // By design, as the manual says: a sideways bar's number that is wider than its bar at full size is left out. The
  // bigger chart has the room in the row to set it at full size, where the smaller one had shrunk it to fit.
  const widerThanBar = (n) => {
    const bar = grown.nodes.find((b) => b.name === n.name.replace(/^label-/, "seg-"));
    return cfg.horizontal && !!bar && engine.textWidth(n.text, cfg.style?.fontSize ?? 12) > bar.w;
  };
  const names = new Set(big.map((n) => n.name));
  const words = big.map((n) => String(n.text)).join("\n");
  const gone = labels(scene)
    .filter((n) => !names.has(n.name) && !words.includes(String(n.text).replace(/…$/, "")))
    .filter((n) => !(/^label-/.test(n.name ?? "") && widerThanBar(n)));
  return [...new Set(gone.map((n) => family(n.name)))].map((f) => {
    const lost = gone.filter((n) => family(n.name) === f).map((n) => `${n.name} "${n.text}"`);
    return finding("lost-on-grow", `${cfg.kind} ${f}`, `${lost} drawn at ${cfg.width}x${cfg.height}, not at 1.25x`);
  });
}

/** Turning a chart on its side changes where the numbers stand, never which numbers they are. */
function rotatedDiffers(cfg, scene, engine) {
  const turns = ["stacked", "clustered", "stacked100", "waterfall", "line", "area", "combo", "boxplot"];
  if (!isRoomy(cfg) || !turns.includes(cfg.kind)) return [];
  if (
    cfg.axisBreak ||
    cfg.multiples ||
    Object.keys(cfg.decorations ?? {}).some((k) => ["variance", "barStyle"].includes(k))
  )
    return [];
  const other = engine.buildChart({ ...cfg, horizontal: !cfg.horizontal });
  const numbers = (s) =>
    s.nodes
      // Segment labels are left out: a bar lying down has other room than one standing, so which fit differs by right.
      .filter((n) => isText(n) && /^(total|combo-label|median-label)/.test(n.name ?? ""))
      .map((n) => `${n.name}=${n.text}`);
  const [a, b] = [numbers(scene), numbers(other)];
  const [up, side] = cfg.horizontal ? [b, a] : [a, b];
  const only = (x, y) => x.filter((v) => !y.includes(v));
  return [
    ...new Set([
      ...only(up, side).map((v) => `${family(v.split("=")[0])} only upright`),
      ...only(side, up).map((v) => `${family(v.split("=")[0])} only sideways`),
    ]),
  ].map((w) =>
    finding(
      "rotated-differs",
      `${cfg.kind} ${w}`,
      `upright ${only(up, side).slice(0, 5)} / sideways ${only(side, up).slice(0, 5)}`,
    ),
  );
}

/** Every finding on one chart. `drawn` is what `configFor` says about how its data was made. */
export function check(cfg, engine, drawn = { profile: "", longNames: false }) {
  let scene;
  try {
    scene = engine.buildChart(cfg);
  } catch (e) {
    if (e?.name === "NodeBudgetExceeded") return [];
    return [
      finding(
        "crash",
        `${cfg.kind} ${String(e?.message).slice(0, 80)}`,
        String(e?.stack).split("\n").slice(0, 4).join(" | "),
      ),
    ];
  }
  const texts = scene.nodes.filter(isText);
  const boxes = texts.map((t) => textInk(t, engine));
  return [
    ...broken(scene),
    ...outside(scene, engine),
    ...overlaps(texts, boxes),
    ...unreadable(scene, engine),
    ...struck(scene, engine),
    ...wrongNumbers(cfg, scene),
    ...missing(cfg, scene, drawn),
    ...lostOnGrow(cfg, scene, engine),
    ...rotatedDiffers(cfg, scene, engine),
  ];
}

/**
 * The smallest config that still shows `signature`: each option and decoration
 * is taken away in turn and stays away if the finding survives without it.
 */
export function shrink(cfg, signature, engine, drawn) {
  const shows = (c) => check(c, engine, drawn).some((f) => f.signature === signature);
  let best = structuredClone(cfg);
  const drop = (where, key) => {
    const next = structuredClone(best);
    delete (where ? next[where] : next)[key];
    if (shows(next)) best = next;
  };
  for (const key of Object.keys(best.decorations ?? {})) drop("decorations", key);
  for (const key of Object.keys(best))
    if (!["kind", "width", "height", "data", "decorations"].includes(key)) drop(null, key);
  // Then the data: fewer series, fewer categories.
  const trim = (change) => {
    const next = structuredClone(best);
    if (change(next) !== false && shows(next)) {
      best = next;
      return true;
    }
    return false;
  };
  for (let i = best.data.series.length - 1; i >= 0; i--)
    trim((c) => (c.data.series.length > 1 ? c.data.series.splice(i, 1) : false));
  for (let i = best.data.categories.length - 1; i >= 0; i--)
    trim((c) => {
      if (c.data.categories.length <= 1) return false;
      c.data.categories.splice(i, 1);
      for (const s of c.data.series) s.values.splice(i, 1);
    });
  return best;
}
