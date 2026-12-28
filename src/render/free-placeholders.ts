/**
 * Which placeholders on a slide are EMPTY BODY SPACE rather than something to avoid.
 *
 * A fresh "Title and Content" slide carries two placeholders, and both used to count as occupied,
 * so no chart ever had room beside or below them and every insert fell to the cascade: onto the
 * body placeholder and 43pt up into the title. An empty body or content placeholder is the space
 * a chart is MEANT to go into. A title is not: an empty title still holds the place the user will
 * type in, so it stays an obstacle.
 *
 * ASKED ONLY OF PLACEHOLDERS, AND IN TWO STEPS. The type and what the placeholder contains come
 * first; its text is read only for the ones that could be free. A placeholder that holds a table, a
 * picture or a chart reports a contained type, and reading text from it would be a read the host
 * may refuse. The date, footer and slide-number placeholders are not asked at all: on PowerPoint for
 * the web re-addressing the date one rejects the whole sync (see `makeDatePlaceholder` in the test
 * host), and they are never body space anyway.
 *
 * ANY REFUSAL ANSWERS "NONE ARE FREE", which is what placement did before this existed, so a host
 * that will not describe its placeholders loses the convenience and nothing else. The API docs say
 * `containedType` is `null` for an empty placeholder; that has not been checked against a real
 * host, and any other answer keeps the placeholder occupied.
 */
import { READBACK_TIMEOUT_MS } from "./host-timing";
import { boundedSync } from "./host-deadline";
import { isFurniturePlaceholder, isPlaceholderShape } from "./chart-tags";

/** The placeholder kinds that are body space. Titles, subtitles and footers are not. */
const BODY_TYPE = /^(body|content|verticalbody|verticalcontent)$/;

/** What an EMPTY placeholder reports as the type of what it contains: `null` (PowerPointApi 1.8 docs). */
const EMPTY_CONTAINED = new Set(["", "unsupported"]);

/**
 * The most placeholders whose TEXT is asked for in one read. The text of a body placeholder can be a megabyte, and
 * a layout of hundreds of placeholders the host calls empty (`unsupported` is also what a text body that holds text
 * can report) would transfer all of it just to be told which are blank: 2,000 of 1 MiB were 2,000 MiB. A real slide
 * has a handful; one past this many is not offered as free, the chart goes beside it, and nothing is read of it.
 */
export const MAX_BODY_TEXT_READS = 64;

/**
 * How much of a placeholder's text is ever transferred: its first this many characters, and its length. A
 * placeholder is free only when its whole text is blank, so longer text is "not free" without being read (a body
 * placeholder can hold 32 MiB and a host sends the whole string for `textRange.text`: 64 of them, 2 GiB).
 */
export const FREE_TEXT_PROBE = 256;

const lower = (v: unknown): string => String(v ?? "").toLowerCase();

/**
 * The shapes, out of `items`, that are empty body or content placeholders, each with whether it is
 * a content slot (made to hold a chart) or a text body. Empty when the host cannot say.
 */
export async function emptyBodyPlaceholders(
  context: PowerPoint.RequestContext,
  items: PowerPoint.Shape[],
): Promise<Map<PowerPoint.Shape, "content" | "body">> {
  const none = new Map<PowerPoint.Shape, "content" | "body">();
  const candidates = items.filter((s) => isPlaceholderShape(s) && !isFurniturePlaceholder(s));
  if (!candidates.length) return none;
  try {
    const formats = candidates.map((s) => {
      const format = (s as unknown as { placeholderFormat: PowerPoint.PlaceholderFormat }).placeholderFormat;
      format.load("type,containedType");
      return format;
    });
    await boundedSync(context, "reading the slide's placeholders", READBACK_TIMEOUT_MS);
    const bodies = candidates
      .filter((_, i) => BODY_TYPE.test(lower(formats[i].type)) && EMPTY_CONTAINED.has(lower(formats[i].containedType)))
      .slice(0, MAX_BODY_TEXT_READS);
    if (!bodies.length) return none;
    const heads = bodies.map((s) => {
      const range = s.textFrame.textRange;
      range.load("length");
      const head = range.getSubstring(0, FREE_TEXT_PROBE);
      head.load("text");
      return { range, head };
    });
    await boundedSync(context, "reading the slide's placeholders", READBACK_TIMEOUT_MS);
    const free = new Map<PowerPoint.Shape, "content" | "body">();
    bodies.forEach((s, i) => {
      const { range, head } = heads[i];
      // Free only when the whole text fits the probe and is blank; longer text is "not free" unread.
      if (typeof head.text !== "string" || head.text.trim() !== "" || !(range.length <= FREE_TEXT_PROBE)) return;
      free.set(s, /content/.test(lower(formats[candidates.indexOf(s)].type)) ? "content" : "body");
    });
    return free;
  } catch {
    return none;
  }
}
