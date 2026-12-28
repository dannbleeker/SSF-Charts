/**
 * The code point of the "0" of every Unicode decimal-digit block (general category Nd), ascending. Every Nd block is
 * ten contiguous code points, so a digit's value is its distance from the nearest zero at or below it. A literal, not
 * a scan at load; `test/datasheet-native-digits.test.ts` asserts it equals a scan of `\p{Nd}`.
 */
export const DECIMAL_DIGIT_ZEROS: readonly number[] = [
  0x30, 0x660, 0x6f0, 0x7c0, 0x966, 0x9e6, 0xa66, 0xae6, 0xb66, 0xbe6, 0xc66, 0xce6, 0xd66, 0xde6, 0xe50, 0xed0, 0xf20,
  0x1040, 0x1090, 0x17e0, 0x1810, 0x1946, 0x19d0, 0x1a80, 0x1a90, 0x1b50, 0x1bb0, 0x1c40, 0x1c50, 0xa620, 0xa8d0,
  0xa900, 0xa9d0, 0xa9f0, 0xaa50, 0xabf0, 0xff10, 0x104a0, 0x10d30, 0x10d40, 0x11066, 0x110f0, 0x11136, 0x111d0,
  0x112f0, 0x11450, 0x114d0, 0x11650, 0x116c0, 0x116d0, 0x116da, 0x11730, 0x118e0, 0x11950, 0x11bf0, 0x11c50, 0x11d50,
  0x11da0, 0x11de0, 0x11f50, 0x16130, 0x16a60, 0x16ac0, 0x16b50, 0x16d70, 0x1ccf0, 0x1d7ce, 0x1d7d8, 0x1d7e2, 0x1d7ec,
  0x1d7f6, 0x1e140, 0x1e2f0, 0x1e4f0, 0x1e5f1, 0x1e950, 0x1fbf0,
];

/**
 * What a thousands group may be separated by: a plain, no-break, narrow no-break (fr-FR) or thin space, or the
 * APOSTROPHE de-CH, fr-CH and it-CH print ("1'234.50", and U+2019). Nothing else uses an apostrophe between digits,
 * so unlike a comma it names a thousands mark and nothing more.
 */
export const GROUP_GAP = String.raw`[ \u{a0}\u{202f}\u{2009}'\u{2019}]`;

/** The value 0-9 of a decimal-digit code point (Nd), found from its block's zero. */
function digitValue(cp: number): number {
  let lo = 0;
  let hi = DECIMAL_DIGIT_ZEROS.length - 1;
  while (lo < hi) {
    const mid = (lo + hi + 1) >> 1;
    if (DECIMAL_DIGIT_ZEROS[mid] <= cp) lo = mid;
    else hi = mid - 1;
  }
  return cp - DECIMAL_DIGIT_ZEROS[lo];
}

/**
 * Text with native digits and separators spelled the way a pattern of ASCII digits expects: "٢٥" -> "25",
 * "٣٫٥" -> "3.5", "٢٥٪" -> "25%".
 *
 * Every Unicode decimal digit (`\p{Nd}`) is read as its value. The Arabic decimal (U+066B), thousands (U+066C) and
 * percent (U+066A) marks each name exactly one separator, so mapping them is not a guess. The invisible direction
 * marks (ALM, LRM, RLM) that RTL locales put round a number are dropped: `trim` does not remove them. Latin input
 * passes through untouched.
 */
export function latinNumerals(text: string): string {
  return text
    .replace(/[\u{61c}\u{200e}\u{200f}]/gu, "")
    .replace(/\p{Nd}/gu, (d) => (d <= "9" ? d : String(digitValue(d.codePointAt(0) as number))))
    .replace(/\u{66b}/gu, ".")
    .replace(/\u{66c}/gu, ",")
    .replace(/\u{66a}/gu, "%");
}
