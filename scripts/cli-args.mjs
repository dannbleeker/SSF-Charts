/**
 * The command line of a tool script, read one way: `--help` (or `-h`) prints the usage on stdout and exits 0; an argument the
 * script does not know, a flag with no value, too few or too many files print the problem and the usage on stderr and exit 2.
 * Scripts that each read their own arguments let some of those through without a word (`--days=3` read as 7, `--help`
 * taken as a file name). A script lists what it takes and gets the rest for nothing.
 *
 * spec: { usage: "usage: node scripts/x.mjs …", flags: { "--json": false, "--days": true }, min, max }
 * `flags` maps each flag to whether it takes a value, given as `--flag value` or `--flag=value`; `--` ends the flags.
 * `whole` lists value flags that must be a whole number of 0 or more (`--retry 2.5` and `--retry x` were read as 0).
 */

/** The pure half: what the arguments say, or the problem with them. Nothing is printed and nothing exits. */
export function parseArgs(argv, spec) {
  const { flags: known = {}, whole = [], min = 0, max = Infinity } = spec;
  const files = [];
  const flags = {};
  let rest = false;
  for (let i = 0; i < argv.length; i++) {
    const arg = argv[i];
    if (rest || !arg.startsWith("-")) {
      files.push(arg);
    } else if (arg === "--") {
      rest = true;
    } else if (arg === "--help" || arg === "-h") {
      return { help: true };
    } else {
      const eq = arg.startsWith("--") ? arg.indexOf("=") : -1;
      const name = eq === -1 ? arg : arg.slice(0, eq);
      if (!Object.hasOwn(known, name))
        return { problem: `unknown argument: ${arg} (a file name that starts with a dash goes after \`--\`)` };
      if (!known[name]) {
        if (eq !== -1) return { problem: `${name} takes no value` };
        flags[name] = true;
      } else if (eq !== -1) {
        flags[name] = arg.slice(eq + 1);
      } else if (argv[i + 1] === undefined || argv[i + 1].startsWith("--")) {
        return { problem: `${name} needs a value` };
      } else {
        flags[name] = argv[++i];
      }
    }
  }
  for (const name of whole) {
    if (flags[name] !== undefined && !/^\d+$/.test(flags[name]))
      return { problem: `${name} needs a whole number of 0 or more, not "${flags[name]}"` };
  }
  if (files.length < min) return { problem: min === 1 ? "a file is needed" : `${min} or more files are needed` };
  if (files.length > max) return { problem: `unexpected argument: ${files[max]}` };
  return { files, flags };
}

/**
 * What `read` makes of the input file `path`. One that is missing, is not JSON or is not the report the script reads is "not
 * attempted", which is exit 2 and a sentence, not a stack and the 1 that says the script found something.
 */
export function readInput(path, read) {
  try {
    return read(path);
  } catch (err) {
    console.error(`could not read ${path}: ${oneLine(err.message)}`);
    process.exit(2);
  }
}

/** The folder a script is to write into, made if it is not there: the same exit 2 and one sentence where it cannot be. */
export function outFolder(path, make) {
  try {
    make(path);
  } catch (err) {
    console.error(`could not write to ${path}: ${oneLine(err.message)}`);
    process.exit(2);
  }
}

/** The list a report holds, for `readInput`: refused when it is no list, or when an item is not what the script goes on to read. */
export function listOf(items, isOne, what) {
  if (!Array.isArray(items) || !items.every((item) => item && isOne(item)))
    throw new Error(`it holds no list of ${what}`);
  return items;
}

/**
 * Text out of a file made safe to print on a terminal: the controls (an escape code clears the screen or sets the window's title;
 * U+009B is an 8-bit one), the line and paragraph separators, the direction marks and other characters nobody sees are written out as \uXXXX. Tabs, line ends and
 * the carriage return that ends a progress line stay.
 */
export const plain = (text) =>
  text.replace(
    // The controls are the point of the pattern.
    // eslint-disable-next-line no-control-regex
    /\r(?!\n|$)|[\u0000-\u0008\u000b\u000c\u000e-\u001f\u007f-\u009f\u2028\u2029\u2800\p{Cs}]|(?!\u200c|\u200d|\ufe0e|\ufe0f)[\p{DI}\p{Cf}]/gu,
    (c) => c.replace(/[^]/g, (u) => "\\u" + u.charCodeAt(0).toString(16).padStart(4, "0")),
  );

/** `plain`, on one line: what a file gives as a name cannot start a line of its own and pass for one of the script's. */
export const oneLine = (text) => plain(text).replace(/[\r\n\t]/g, (c) => JSON.stringify(c).slice(1, -1));

/** `JSON.parse` of a file whose texts are printed: a line break in one of them is read as the two characters it is written with. */
export const parseOneLine = (json) =>
  JSON.parse(
    json.replace(/\\(?:u000([adAD])|[^])/g, (m, code) =>
      /^.[nr]$/.test(m) ? "\\" + m : code ? "\\\\" + (/a/i.test(code) ? "n" : "r") : m,
    ),
  );

/** Everything the script prints from here on goes through `plain`: a deck, a crash report or a run log is not ours. */
function printPlain() {
  for (const stream of [process.stdout, process.stderr]) {
    if (stream.printsPlain) continue;
    stream.printsPlain = true;
    // No colours: `console` writes them as escape codes, which come out here as text.
    stream.getColorDepth = () => 1;
    const write = stream.write.bind(stream);
    stream.write = (chunk, ...rest) => write(typeof chunk === "string" ? plain(chunk) : chunk, ...rest);
  }
}

/** The arguments as `{ files, flags }`; on `--help` or a problem, says so and exits. */
export function readArgs(argv, spec) {
  printPlain();
  const read = parseArgs(argv, spec);
  if (read.help) {
    console.log(spec.usage);
    process.exit(0);
  }
  if (read.problem) {
    console.error(`${read.problem}\n${spec.usage}`);
    process.exit(2);
  }
  return read;
}
