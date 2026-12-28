// A number in words, in figures of another kind or with its ending, as a field's switch asks for it (ECMA-376 Part 1
// 17.16.4.3): \* CardText "two hundred five", \* DollarText "nine and 20/100". In words in English alone.
const ONES = "zero one two three four five six seven eight nine ten eleven twelve thirteen fourteen fifteen sixteen seventeen eighteen nineteen".split(" ");
const TENS = "zero ten twenty thirty forty fifty sixty seventy eighty ninety".split(" ");
const SCALES = [[1e9, "billion"], [1e6, "million"], [1e3, "thousand"], [100, "hundred"]] as const;

function cardinal(n: number): string {
  if (n < 20) return ONES[n] ?? "";
  if (n < 100) return `${TENS[Math.floor(n / 10)] ?? ""}${n % 10 === 0 ? "" : `-${ONES[n % 10] ?? ""}`}`;
  const [size, name] = SCALES.find(([s]) => n >= s) ?? [100, "hundred"];
  return `${cardinal(Math.floor(n / size))} ${name}${n % size === 0 ? "" : ` ${cardinal(n % size)}`}`;
}

const IRREGULAR: Readonly<Record<string, string>> = { one: "first", two: "second", three: "third", five: "fifth", eight: "eighth", nine: "ninth", twelve: "twelfth" };
const ordinalWords = (n: number): string => cardinal(n).replace(/[a-z]+$/u, (w) => IRREGULAR[w] ?? (w.endsWith("y") ? `${w.slice(0, -1)}ieth` : `${w}th`));
const ending = (n: number): string => (n % 100 >= 11 && n % 100 <= 13 ? "th" : (["th", "st", "nd", "rd"][n % 10] ?? "th"));

const ROMAN = [[1000, "m"], [900, "cm"], [500, "d"], [400, "cd"], [100, "c"], [90, "xc"], [50, "l"], [40, "xl"], [10, "x"], [9, "ix"], [5, "v"], [4, "iv"], [1, "i"]] as const;
function roman(n: number): string {
  const [size, sign] = ROMAN.find(([s]) => n >= s) ?? [0, ""];
  return size === 0 ? "" : sign + roman(n - size);
}

/** The switches that ask for it, in small letters. */
const FORMS: Readonly<Record<string, (n: number) => string | null>> = {
  cardtext: (n) => cardinal(Math.round(n)),
  dollartext: (n) => `${cardinal(Math.floor(n))} and ${String(Math.round((n - Math.floor(n)) * 100)).padStart(2, "0")}/100`,
  ordtext: (n) => ordinalWords(Math.round(n)),
  ordinal: (n) => `${Math.round(n)}${ending(Math.round(n))}`,
  roman: (n) => (n < 4000 ? roman(Math.round(n)) : null),
  arabic: (n) => String(Math.round(n)),
};
const ENGLISH = new Set(["cardtext", "dollartext", "ordtext", "ordinal"]);

/** The number as a switch of this name has it; null where it is of another kind; "unknown" where ao has no words in the language. */
export function inFigures(n: number, name: string, lid: string): string | "unknown" | null {
  const form = FORMS[name.toLowerCase()];
  if (form === undefined) return null;
  if (n < 0 || n >= 1e12 || (ENGLISH.has(name.toLowerCase()) && !/^en(?:-|$)/iu.test(lid))) return "unknown";
  const text = form(n);
  // Roman with a capital gives capitals (17.16.4.3).
  return text === null ? "unknown" : name.startsWith("R") ? text.toUpperCase() : text;
}
