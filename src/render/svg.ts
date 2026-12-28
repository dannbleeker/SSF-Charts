import { polar, symbolPoints, dashKind } from "../core/geometry";
import { isNamedColor } from "../core/color";
import { LINE_PITCH, labelLines, type Scene, type SceneNode } from "../core/scene";

/**
 * Characters XML 1.0 forbids OUTRIGHT: they cannot be escaped, only removed. The C0 controls except tab/LF/CR, UNPAIRED
 * surrogates (a well-formed pair is a legal astral character and must survive), and the two permanently unassigned code
 * points. A single one makes the whole document unparseable (and a .pptx corrupt in PowerPoint).
 */
/* eslint-disable no-control-regex -- matching control characters is the point */
const XML_ILLEGAL =
  /([\uD800-\uDBFF][\uDC00-\uDFFF])|[\u0000-\u0008\u000B\u000C\u000E-\u001F\uFFFE\uFFFF]|[\uD800-\uDFFF]/g;
/* eslint-enable no-control-regex */

/**
 * Drop what XML cannot represent. Coerces first: the type says `string`, but a config is a pasted file and a title of
 * `2024` arrives as a number. `String()` rather than a rejection: an object comes out as `[object Object]`, visible
 * nonsense the author can fix, which beats a chart that did not draw.
 */
export const xmlText = (s: string) => String(s ?? "").replace(XML_ILLEGAL, (_, pair?: string) => pair ?? "");

/** Alt text on one line: every line break (CR, LF, VT, FF, NEL, LS, PS) reads as a space, since `xmlText` would delete VT and FF and glue the words. */
export const altLine = (s: string) =>
  xmlText(String(s ?? "").replace(/[\s\u0085]+/g, (gap) => (/[\n\r\v\f\u0085\u2028\u2029]/.test(gap) ? " " : gap)));

const esc = (s: string) =>
  xmlText(s).replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;").replace(/"/g, "&quot;");

/*
 * A label's lines (`labelLines`) and their pitch (`LINE_PITCH`) come from `src/core/scene.ts`, where the layout sizes a
 * label's box from the same two. A pasted header can carry a line break, which SVG collapses to a space inside one
 * `<text>`, so each line is drawn as its own `<tspan>`.
 */

/**
 * Colours reach the scene graph verbatim from ChartConfig and are interpolated straight into SVG paint attributes. A value
 * like `#000"><image href=x onerror=alert(1)>` would break out of the attribute and inject nodes that execute when this SVG
 * is assigned via innerHTML (the pane preview): stored XSS through a POWERCHART_CONFIG shape tag. So only the shapes a paint
 * can legitimately take are allowed; anything else falls back to a safe ink. Everything inside the parentheses is limited to
 * digits, `.`, `,`, whitespace, `%`, `/`, `+`, `-` and the word `deg`: no quote, `<`, `>`, `&` or `*`, so nothing can close
 * the attribute, open a tag or an entity, or start a CSS comment. The `i` flag, the `/` (CSS Color 4's alpha separator),
 * the signs and `deg` match what the other sinks (`toRgb`, `readHex` in `skill/scripts/pptx-paint.mjs`) read, so the
 * preview and the deck draw one colour. The other angle units (`turn`, `rad`, `grad`) are deliberately NOT admitted:
 * `toRgb` drops the unit, so those hues are misread by every sink.
 */
const PAINT_OK = /^(#[0-9a-f]{3,8}|(?:rgba?|hsla?)\((?:[\d.,\s%/+-]|deg)+\)|url\(#[\w.-]+\)|[a-z]{1,24})$/i;
/**
 * A BARE hex string, `#` omitted: OOXML's own spelling. It is normalised, not allowed: `AABBCC` is a run of letters that
 * the named-colour arm of the allow-list would pass through as an invalid SVG paint, so the `#` is put back and the value
 * goes through the same allow-list as everything else.
 */
const BARE_HEX = /^([0-9a-fA-F]{3}|[0-9a-fA-F]{6})$/;
/**
 * A paint the markup can carry, or `fallback`. Trimmed first, like the other colour parsers; a non-string reads as empty.
 */
const paintOr = (c: unknown, fallback: string): string => {
  const raw = typeof c === "string" ? c.trim() : "";
  // A named colour wins the string, as in `toRgb`; no CSS name is bare hex today, and this ordering keeps it true.
  const t = !isNamedColor(raw) && BARE_HEX.test(raw) ? `#${raw}` : raw;
  return t && PAINT_OK.test(t) ? t : fallback;
};
const paint = (c: unknown): string => paintOr(c, "#000000");

/**
 * NUMERIC attributes are the second injection surface, which the colour allow-list does not cover: ChartConfig's numeric
 * fields are only `number` in TypeScript, so untrusted JSON (a `#c=` share link, an imported config, a shape tag from
 * another deck) can carry a STRING such as `'10"><image href=x onerror=alert(1) /><text x="'` into an attribute, and the
 * pane assigns this SVG via innerHTML. Coerce to a finite number or fall back.
 */
const num = (v: unknown, fallback: number): number => {
  const n = typeof v === "number" ? v : Number(v);
  return Number.isFinite(n) ? n : fallback;
};

/** Hatch/dot pattern tiles: series-colored base with white strokes over it. */
const PATTERN_TILE: Record<string, (id: string, color: string) => string> = {
  diagonal: (id, c) =>
    `<pattern id="${id}" width="5" height="5" patternUnits="userSpaceOnUse" patternTransform="rotate(45)"><rect width="5" height="5" fill="${c}"/><line x1="0" y1="0" x2="0" y2="5" stroke="#ffffff" stroke-width="1.4" stroke-opacity="0.75"/></pattern>`,
  crosshatch: (id, c) =>
    `<pattern id="${id}" width="6" height="6" patternUnits="userSpaceOnUse" patternTransform="rotate(45)"><rect width="6" height="6" fill="${c}"/><path d="M 0 0 V 6 M 0 0 H 6" stroke="#ffffff" stroke-width="1.1" stroke-opacity="0.7"/></pattern>`,
  dots: (id, c) =>
    `<pattern id="${id}" width="6" height="6" patternUnits="userSpaceOnUse"><rect width="6" height="6" fill="${c}"/><circle cx="3" cy="3" r="1.1" fill="#ffffff" fill-opacity="0.8"/></pattern>`,
  horizontal: (id, c) =>
    `<pattern id="${id}" width="5" height="5" patternUnits="userSpaceOnUse"><rect width="5" height="5" fill="${c}"/><line x1="0" y1="1" x2="5" y2="1" stroke="#ffffff" stroke-width="1.4" stroke-opacity="0.75"/></pattern>`,
};

// A fragment id must be a safe token: an rgb()/hsl() paint carries "(", ")" and ",", which break the <pattern id> and
// make url(#…) unresolvable, since the URL parser stops at the first ")". Hex ids are unchanged.
const patternId = (pattern: string, color: string) => `p-${pattern}-${color.replace("#", "").replace(/[^\w-]/g, "-")}`;

/**
 * The tile builder for a pattern name, or undefined.
 *
 * `PATTERN_TILE[name]` alone reaches Object.prototype (`"__proto__"`, `"constructor"`, `"toString"`), and the name is
 * unvalidated config, so only own keys count.
 */
const patternTile = (pattern: string) =>
  Object.prototype.hasOwnProperty.call(PATTERN_TILE, pattern) ? PATTERN_TILE[pattern] : undefined;

/** Render a scene to a standalone SVG string (1pt = 1px). */
export function sceneToSvg(scene: Scene, opts: { background?: string } = {}): string {
  const parts: string[] = [];
  parts.push(
    `<svg xmlns="http://www.w3.org/2000/svg" width="${num(scene.width, 480)}" height="${num(scene.height, 300)}" viewBox="0 0 ${num(scene.width, 480)} ${num(scene.height, 300)}" font-family="Segoe UI, Arial, sans-serif" role="img">`,
  );
  // Accessible name and description as the first children of the root (WCAG 1.1.1): no id/aria wiring, so inline charts
  // cannot collide on ids. An UNTITLED chart has only the generated summary, and <desc> maps to the description alone
  // (role="img" with no name fails axe-core's role-img-alt), so the summary becomes the name.
  if (scene.title) {
    parts.push(`<title>${esc(scene.title)}</title>`);
    if (scene.desc) parts.push(`<desc>${esc(scene.desc)}</desc>`);
  } else if (scene.desc) {
    parts.push(`<title>${esc(scene.desc)}</title>`);
  }
  // One <pattern> def per (pattern, color) pair used by the scene's rects.
  const defs = new Map<string, string>();
  for (const n of scene.nodes) {
    const tile = n.kind === "rect" && n.pattern ? patternTile(n.pattern) : undefined;
    if (tile && n.kind === "rect" && n.pattern) {
      const fill = paint(n.fill);
      const id = patternId(n.pattern, fill);
      if (!defs.has(id)) defs.set(id, tile(id, fill));
    }
  }
  if (defs.size) parts.push(`<defs>${[...defs.values()].join("")}</defs>`);
  if (opts.background) {
    // An unreadable background falls back to white, not `paint`'s black: this rect covers the whole canvas and would paint
    // the chart out.
    parts.push(`<rect width="100%" height="100%" fill="${paintOr(opts.background, "#ffffff")}"/>`);
  }
  for (const n of scene.nodes) parts.push(nodeToSvg(n));
  parts.push("</svg>");
  return parts.join("\n");
}

function nodeToSvg(n: SceneNode): string {
  switch (n.kind) {
    case "rect": {
      const stroke = n.stroke ? ` stroke="${paint(n.stroke)}" stroke-width="${num(n.strokeWidth, 1)}"` : "";
      const fill = n.pattern && patternTile(n.pattern) ? `url(#${patternId(n.pattern, paint(n.fill))})` : paint(n.fill);
      return `<rect x="${r(n.x)}" y="${r(n.y)}" width="${r(n.w)}" height="${r(n.h)}" fill="${fill}"${stroke}${name(n)}/>`;
    }
    case "line": {
      // `dashKind` decides, not `length`: an array with no positive finite value is not a dash. All three sinks ask it.
      const dash = dashKind(n.dash) !== "none" ? ` stroke-dasharray="${n.dash!.map((d) => num(d, 0)).join(" ")}"` : "";
      return `<line x1="${r(n.x1)}" y1="${r(n.y1)}" x2="${r(n.x2)}" y2="${r(n.y2)}" stroke="${paint(n.stroke)}" stroke-width="${num(n.strokeWidth, 1)}"${dash}${name(n)}/>`;
    }
    case "text": {
      const anchor = n.align === "left" ? "start" : n.align === "right" ? "end" : "middle";
      const x = n.align === "left" ? n.x : n.align === "right" ? n.x + n.w : n.x + n.w / 2;
      // Approximate vertical alignment with baseline offsets.
      const lines = labelLines(n.text);
      // The block of lines hangs from the top, sits on the bottom or centres on the middle, as a PowerPoint text box with
      // that anchor does, so the first baseline moves up by the lines beneath it.
      const rise =
        (lines.length - 1) * n.fontSize * LINE_PITCH * (n.valign === "top" ? 0 : n.valign === "bottom" ? 1 : 0.5);
      const y =
        (n.valign === "top"
          ? n.y + n.fontSize
          : n.valign === "bottom"
            ? n.y + n.h - n.fontSize * 0.25
            : n.y + n.h / 2 + n.fontSize * 0.36) - rise;
      const weight = n.bold ? ` font-weight="600"` : "";
      const family = n.fontFamily ? ` font-family="${esc(n.fontFamily)}"` : "";
      // `num` only replaces a non-finite size, so the font size is floored here, like the other sinks: `font-size="0"`
      // renders nothing and a negative one is invalid, so the label would take the inherited size.
      // One `<tspan>` per line, each placed absolutely: SVG never breaks a line on a newline.
      const body =
        lines.length === 1
          ? esc(lines[0])
          : lines
              .map((line, i) =>
                line ? `<tspan x="${r(x)}" y="${r(y + i * n.fontSize * LINE_PITCH)}">${esc(line)}</tspan>` : "",
              )
              .join("");
      return `<text x="${r(x)}" y="${r(y)}" font-size="${Math.max(0.01, num(n.fontSize, 12))}" fill="${paint(n.color)}" text-anchor="${anchor}"${weight}${family}${name(n)}>${body}</text>`;
    }
    case "ellipse": {
      const stroke = n.stroke ? ` stroke="${paint(n.stroke)}" stroke-width="${num(n.strokeWidth, 1)}"` : "";
      return `<ellipse cx="${r(n.cx)}" cy="${r(n.cy)}" rx="${r(n.rx)}" ry="${r(n.ry)}" fill="${paint(n.fill)}"${stroke}${name(n)}/>`;
    }
    case "chevron": {
      // Fixed notch fraction. The PowerPoint renderers name the native chevron/homePlate preset, whose default point depth
      // differs: an intentional preview-vs-deck approximation (parity contract in scene.ts).
      const notch = n.h * 0.28;
      const left = n.flatLeft
        ? `M ${r(n.x)} ${r(n.y)}`
        : `M ${r(n.x)} ${r(n.y)} L ${r(n.x + notch)} ${r(n.y + n.h / 2)} L ${r(n.x)} ${r(n.y + n.h)}`;
      const d = n.flatLeft
        ? `M ${r(n.x)} ${r(n.y)} L ${r(n.x + n.w - notch)} ${r(n.y)} L ${r(n.x + n.w)} ${r(n.y + n.h / 2)} L ${r(n.x + n.w - notch)} ${r(n.y + n.h)} L ${r(n.x)} ${r(n.y + n.h)} Z`
        : `${left} L ${r(n.x)} ${r(n.y + n.h)} L ${r(n.x + n.w - notch)} ${r(n.y + n.h)} L ${r(n.x + n.w)} ${r(n.y + n.h / 2)} L ${r(n.x + n.w - notch)} ${r(n.y)} Z`;
      return `<path d="${d}" fill="${paint(n.fill)}"${name(n)}/>`;
    }
    case "wedge": {
      const stroke = n.stroke ? ` stroke="${paint(n.stroke)}" stroke-width="${num(n.strokeWidth, 1)}"` : "";
      // A full 360° span has coincident start/end points, so the arc collapses
      // and SVG draws nothing. Emit an explicit circle (or ring) instead.
      if (n.endAngle - n.startAngle >= 359.9) {
        const ring = (rad: number, sweep: number) => {
          const a = polar(n.cx, n.cy, rad, 0);
          const b = polar(n.cx, n.cy, rad, 180);
          return `M ${r(a.x)} ${r(a.y)} A ${r(rad)} ${r(rad)} 0 1 ${sweep} ${r(b.x)} ${r(b.y)} A ${r(rad)} ${r(rad)} 0 1 ${sweep} ${r(a.x)} ${r(a.y)} Z`;
        };
        const d = n.innerR > 0 ? `${ring(n.r, 1)} ${ring(n.innerR, 0)}` : ring(n.r, 1);
        return `<path d="${d}" fill="${paint(n.fill)}" fill-rule="evenodd"${stroke}${name(n)}/>`;
      }
      const large = n.endAngle - n.startAngle > 180 ? 1 : 0;
      const o1 = polar(n.cx, n.cy, n.r, n.startAngle);
      const o2 = polar(n.cx, n.cy, n.r, n.endAngle);
      let d: string;
      if (n.innerR > 0) {
        const i1 = polar(n.cx, n.cy, n.innerR, n.endAngle);
        const i2 = polar(n.cx, n.cy, n.innerR, n.startAngle);
        d = `M ${r(o1.x)} ${r(o1.y)} A ${r(n.r)} ${r(n.r)} 0 ${large} 1 ${r(o2.x)} ${r(o2.y)} L ${r(i1.x)} ${r(i1.y)} A ${r(n.innerR)} ${r(n.innerR)} 0 ${large} 0 ${r(i2.x)} ${r(i2.y)} Z`;
      } else {
        d = `M ${r(n.cx)} ${r(n.cy)} L ${r(o1.x)} ${r(o1.y)} A ${r(n.r)} ${r(n.r)} 0 ${large} 1 ${r(o2.x)} ${r(o2.y)} Z`;
      }
      return `<path d="${d}" fill="${paint(n.fill)}"${stroke}${name(n)}/>`;
    }
    case "polygon": {
      const pts = n.points.map((p) => `${r(p.x)},${r(p.y)}`).join(" ");
      const fill = n.fill
        ? ` fill="${paint(n.fill)}"${n.fillOpacity != null ? ` fill-opacity="${num(n.fillOpacity, 1)}"` : ""}`
        : ` fill="none"`;
      const stroke = n.stroke
        ? ` stroke="${paint(n.stroke)}" stroke-width="${num(n.strokeWidth, 1)}" stroke-linejoin="round"`
        : "";
      return `<polygon points="${pts}"${fill}${stroke}${name(n)}/>`;
    }
    case "arrowhead": {
      // Narrow isosceles triangle with tip at (x, y), pointing along angle. The PowerPoint renderers' native `triangle`
      // preset is broader: an intentional approximation (parity contract in scene.ts); only the tip and angle are exact.
      const s = n.size;
      return `<path d="M 0 0 L ${-s * 1.8} ${-s * 0.7} L ${-s * 1.8} ${s * 0.7} Z" fill="${paint(n.fill)}" transform="translate(${r(n.x)} ${r(n.y)}) rotate(${r(n.angle)})"${name(n)}/>`;
    }
    case "symbol": {
      // The other two renderers name a preset; here we draw its outline.
      const pts = symbolPoints(n.shape, n.cx, n.cy, n.size)
        .map((p) => `${r(p.x)},${r(p.y)}`)
        .join(" ");
      const stroke = n.stroke
        ? ` stroke="${paint(n.stroke)}" stroke-width="${num(n.strokeWidth, 1)}" stroke-linejoin="round"`
        : "";
      return `<polygon points="${pts}" fill="${paint(n.fill)}"${stroke}${name(n)}/>`;
    }
  }
}

const r = (v: number) => Math.round(v * 100) / 100;
const name = (n: SceneNode) => (n.name ? ` data-name="${esc(n.name)}"` : "");
