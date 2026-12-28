/**
 * The sentences this layer writes for a person: in an error's message, or in what a scan says it missed.
 *
 * This layer knows nothing of the pane, so its sentences are English. The pane has them in its catalogue under the text given here,
 * placeholders and all (`test/every-sentence-of-the-renderer-is-in-the-catalogue.test.ts`), and finds them again in a finished
 * message with `eachSaid`, wherever other sentences were joined to them, to say them in its own language.
 */
type Params = Record<string, string | number>;

/** The last sentences said, by their finished English. An action says a handful; the oldest go first. */
const said = new Map<string, { text: string; params?: Params }>();
const MOST_SAID = 100;

/** The finished English of a sentence with its `{placeholders}` filled. `text` is a catalogue key, written out at the call. */
export function say(text: string, params?: Params): string {
  const english = params
    ? text.replace(/\{(\w+)\}/g, (whole, k: string) =>
        Object.prototype.hasOwnProperty.call(params, k) ? String(params[k]) : whole,
      )
    : text;
  said.delete(english);
  said.set(english, { text, params });
  if (said.size > MOST_SAID) said.delete(said.keys().next().value!);
  return english;
}

/** `say` for a sentence about a count: `one` when it is 1 (with the 1 written out), `many` with `{n}` for any other. */
export function sayCount(n: number, one: string, many: string, params?: Params): string {
  return n === 1 ? say(one, params) : say(many, { n, ...params });
}

/** `message` with every sentence said here put through `translate`, the longest first so no sentence is cut by one inside it. */
export function eachSaid(message: string, translate: (text: string, params?: Params) => string): string {
  let out = message;
  for (const english of [...said.keys()].sort((a, b) => b.length - a.length)) {
    if (!out.includes(english)) continue;
    const { text, params } = said.get(english)!;
    out = out.split(english).join(translate(text, params));
  }
  return out;
}
