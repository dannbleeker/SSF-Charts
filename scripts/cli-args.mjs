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
    console.error(`could not read ${path}: ${err.message}`);
    process.exit(2);
  }
}

/** The arguments as `{ files, flags }`; on `--help` or a problem, says so and exits. */
export function readArgs(argv, spec) {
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
