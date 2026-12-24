/**
 * Text from outside (an issue title, a test name, a mutant's replacement) as inert markdown. It goes into an issue
 * body our bot posts, where raw markdown would ping people (@name), embed images, draw links and cross-reference
 * issues. Inside a code span none of that is interpreted, so the text is shown as one, on a single line and capped.
 * The fence is longer than any run of backticks inside, so the text cannot close it early.
 */
export function inertTitle(title) {
  const flat = String(title ?? "")
    .replace(/\s+/g, " ")
    .trim()
    .slice(0, 200);
  const longest = Math.max(0, ...(flat.match(/`+/g) ?? []).map((r) => r.length));
  const fence = "`".repeat(longest + 1);
  return `${fence} ${flat} ${fence}`;
}
