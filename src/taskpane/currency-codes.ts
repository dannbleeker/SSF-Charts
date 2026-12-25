/**
 * ISO 4217 CURRENCY CODES the datasheet reads as a currency sign: "DKK 1.234,50", "1,234 USD".
 *
 * A Danish ERP export prints the code and not a sign, and a cell that read as a gap beside "kr. 1.234" and "€ 1.234,50" was a
 * silent hole in the chart. The list is CLOSED and the code must be in CAPITALS: "abc 5" and "Total 5" are still words, and a
 * rule that read any three letters as a currency would read text as data. The codes that are also English words ("TOP", "ALL",
 * "TRY") are in the list, in capitals only, as they are in the clipboard splitter (`WORDLIKE_CODES` in clipboard-grid.ts), so a
 * pasted "TRY 12,50" is one value there and a number here.
 * `test/number-reading-minus-comma-currency.test.ts` compares the list with the runtime's own, so a code a newer runtime adds is a red
 * test and not a gap.
 */
export const ISO_CURRENCY_CODES: readonly string[] = [
  "AED",
  "AFN",
  "ALL",
  "AMD",
  "ANG",
  "AOA",
  "ARS",
  "AUD",
  "AWG",
  "AZN",
  "BAM",
  "BBD",
  "BDT",
  "BGN",
  "BHD",
  "BIF",
  "BMD",
  "BND",
  "BOB",
  "BRL",
  "BSD",
  "BTN",
  "BWP",
  "BYN",
  "BZD",
  "CAD",
  "CDF",
  "CHF",
  "CLP",
  "CNY",
  "COP",
  "CRC",
  "CUC",
  "CUP",
  "CVE",
  "CZK",
  "DJF",
  "DKK",
  "DOP",
  "DZD",
  "EGP",
  "ERN",
  "ETB",
  "EUR",
  "FJD",
  "FKP",
  "GBP",
  "GEL",
  "GHS",
  "GIP",
  "GMD",
  "GNF",
  "GTQ",
  "GYD",
  "HKD",
  "HNL",
  "HRK",
  "HTG",
  "HUF",
  "IDR",
  "ILS",
  "INR",
  "IQD",
  "IRR",
  "ISK",
  "JMD",
  "JOD",
  "JPY",
  "KES",
  "KGS",
  "KHR",
  "KMF",
  "KPW",
  "KRW",
  "KWD",
  "KYD",
  "KZT",
  "LAK",
  "LBP",
  "LKR",
  "LRD",
  "LSL",
  "LYD",
  "MAD",
  "MDL",
  "MGA",
  "MKD",
  "MMK",
  "MNT",
  "MOP",
  "MRU",
  "MUR",
  "MVR",
  "MWK",
  "MXN",
  "MYR",
  "MZN",
  "NAD",
  "NGN",
  "NIO",
  "NOK",
  "NPR",
  "NZD",
  "OMR",
  "PAB",
  "PEN",
  "PGK",
  "PHP",
  "PKR",
  "PLN",
  "PYG",
  "QAR",
  "RON",
  "RSD",
  "RUB",
  "RWF",
  "SAR",
  "SBD",
  "SCR",
  "SDG",
  "SEK",
  "SGD",
  "SHP",
  "SLE",
  "SLL",
  "SOS",
  "SRD",
  "SSP",
  "STN",
  "SVC",
  "SYP",
  "SZL",
  "THB",
  "TJS",
  "TMT",
  "TND",
  "TOP",
  "TRY",
  "TTD",
  "TWD",
  "TZS",
  "UAH",
  "UGX",
  "USD",
  "UYU",
  "UZS",
  "VES",
  "VND",
  "VUV",
  "WST",
  "XAF",
  "XCD",
  "XCG",
  "XDR",
  "XOF",
  "XPF",
  "XSU",
  "YER",
  "ZAR",
  "ZMW",
  "ZWG",
  "ZWL",
];

/** The codes as one regex alternative, for the currency pattern in `cell-number.ts`. */
export const ISO_CURRENCY_PATTERN = `(?:${ISO_CURRENCY_CODES.join("|")})`;

/**
 * The abbreviations and words that stand for a currency, besides a symbol and an ISO code: what Excel prints on a currency format
 * of a country with no symbol of its own ("12,50 kr", "99,00 zł", "1 234,50 Kč"). ONE LIST AND ONE PATTERN for the clipboard splitter
 * (`clipboard-grid.ts`) and the number reader (`cell-number.ts`): two lists had drifted, and "99,00 zł" split right and read as a gap.
 *
 * TWO KINDS, by what else the letters are. A word that is nothing else is read in ANY case. A short one that is also a unit, a part
 * code or a word ("Ft" and "ft", "Rs" and the RS-232 port, "RM", "Br", "Fr", "Bs", "Gs", "Tk", "Rp", "Kc") is read only AS WRITTEN HERE.
 * Those are also a CODE when a hyphen and a digit follow with no point between ("RM-101", "Fr-4"), and then the cell is text.
 */
export const ANY_CASE_WORDS: readonly string[] = [
  ...["kr", "Sfr", "zł", "zl", "Kč", "Lei"],
  // What the runtime's own currency formats print for the locales Office has (found by formatting every country's currency,
  // symbol and narrow symbol, positive and negative): bg, mk, sq, es-VE, uz, tg, ky, am, fa, ar.
  ...["лв", "ден", "Lekë", "Ksh", "Bs.S", "сом", "сўм", "soʻm", "so'm"],
  ...["ر.س", "ج.م", "د.إ", "د.م", "د.ج", "د.ت", "ریال", "ብር", "රු", "रू", "नेरू"],
];
export const AS_WRITTEN_WORDS: readonly string[] = ["Rs", "Fr", "Ft", "Kc", "Rp", "RM", "Tk", "Br", "Bs", "Gs", "S/"];
// NOT listed, because the same letters are a unit or a label: "kn" (the kuna went when Croatia took the euro in 2023; knots,
// kilonewtons), "R" (rand; a row, a ratio), "K" (kyat; a thousand), "Q" (guatemalan quetzal; a quarter), "KM" (convertible mark;
// kilometres).
export const CURRENCY_ABBREVIATIONS: readonly string[] = [...ANY_CASE_WORDS, ...AS_WRITTEN_WORDS];

/** A word as a pattern that reads it exactly as written. */
const asWritten = (word: string): string => word.replace(/[.*+?^${}()|[\]\\/]/g, "\\$&");

/** "kč" as a pattern that reads either case of every letter: [kK][čČ]. Other characters are escaped for a pattern. */
export const anyCase = (word: string): string =>
  [...word]
    .map((c) => (c.toLowerCase() !== c.toUpperCase() ? `[${c.toLowerCase()}${c.toUpperCase()}]` : asWritten(c)))
    .join("");

/**
 * The words as one regex alternative, each with its optional point. A word read only as written takes a point, or must not be
 * followed by a hyphen and a digit (a part code: "RM-101"); "Fr.-5.00" and "kr-5" are the word and a minus.
 */
export const CURRENCY_ABBREVIATION_PATTERN = `(?:(?:${ANY_CASE_WORDS.map(anyCase).join("|")})\\.?|(?:${AS_WRITTEN_WORDS.map(asWritten).join("|")})(?:\\.|(?![-\u2212]\\d)))`;
