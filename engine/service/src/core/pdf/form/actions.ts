// A field's format, keystroke and calculation scripts, read by Acrobat's AF function names and arguments only:
// JavaScript is never run. A script that is exactly one call of a known AF function is that format or that simple
// calculation; any other script is shown as a script, not checked, and its calculation is not computed. Function
// signatures are from the Acrobat JavaScript API reference, from memory.
import type { FieldFormat } from "@agentic-office/contracts";
import { dictOf, type ObjectDoc, type PdfValue } from "../objects/index.ts";
import { at, resolve, textString } from "../read/index.ts";

type Arg = string | number | boolean | readonly string[];

/** One call `Name(args)` and nothing else but blanks and a closing semicolon, or null. */
export function soleCall(js: string): { readonly name: string; readonly args: Arg[] } | null {
  const m = /^\s*(AF\w+)\s*\(([\s\S]*)\)\s*;?\s*$/u.exec(js);
  if (m === null) return null;
  const args = parseArgs(m[2] ?? "");
  return args === null ? null : { name: m[1] ?? "", args };
}

const STRING = /^"((?:[^"\\]|\\.)*)"|^'((?:[^'\\]|\\.)*)'/u;
const unescape = (s: string): string =>
  s.replace(/\\u([0-9a-fA-F]{4})|\\(.)/gu, (_, u: string | undefined, c: string | undefined) =>
    u === undefined ? (c ?? "") : String.fromCharCode(Number.parseInt(u, 16)),
  );

/** Literal arguments: numbers, strings, booleans, and `new Array(...)` of strings. Anything else is not a literal. */
function parseArgs(text: string): Arg[] | null {
  const out: Arg[] = [];
  let rest = text.trim();
  while (rest.length > 0) {
    const s = STRING.exec(rest);
    const num = /^[-+]?\d*\.?\d+/u.exec(rest);
    const bool = /^(true|false)\b/u.exec(rest);
    const arr = /^new\s+Array\s*\(([^()]*)\)/u.exec(rest);
    if (s !== null) {
      out.push(unescape(s[1] ?? s[2] ?? ""));
      rest = rest.slice(s[0].length);
    } else if (arr !== null) {
      const items = parseArgs(arr[1] ?? "");
      if (items === null || items.some((x) => typeof x !== "string")) return null;
      out.push(items as string[]);
      rest = rest.slice(arr[0].length);
    } else if (bool !== null) {
      out.push(bool[1] === "true");
      rest = rest.slice(bool[0].length);
    } else if (num !== null) {
      out.push(Number(num[0]));
      rest = rest.slice(num[0].length);
    } else return null;
    rest = rest.trimStart();
    if (rest.startsWith(",")) rest = rest.slice(1).trimStart();
    else if (rest.length > 0) return null;
  }
  return out;
}

// AFDate_Format(n) and AFTime_Format(n) pick a pattern by index.
const DATE_PATTERNS = [
  "m/d",
  "m/d/yy",
  "mm/dd/yy",
  "mm/yy",
  "d-mmm",
  "d-mmm-yy",
  "dd-mmm-yy",
  "yy-mm-dd",
  "mmm-yy",
  "mmmm-yy",
  "mmm d, yyyy",
  "mmmm d, yyyy",
  "m/d/yy h:MM tt",
  "m/d/yy HH:MM",
];
const TIME_PATTERNS = ["HH:MM", "h:MM tt", "HH:MM:ss", "h:MM:ss tt"];
const SPECIAL = ["zip", "zip4", "phone", "ssn"] as const;
// AFNumber_Format's negStyle: 0 minus, 1 red, 2 parentheses, 3 parentheses and red.
const NEGATIVE = ["minus", "red", "parens", "red_parens"] as const;

const SCRIPT: FieldFormat = { f: "script" };

/** A whole number from 0 to `max`, or null. */
const whole = (a: Arg | undefined, max: number): number | null =>
  typeof a === "number" && Number.isInteger(a) && a >= 0 && a <= max ? a : null;
const pattern = (a: Arg | undefined): string | null =>
  typeof a === "string" && a !== "" ? a : null;

/** AFNumber_Format(nDec, sepStyle, negStyle, currStyle, strCurrency, bCurrencyPrepend): all six, each in range. */
function numberFormat(args: readonly Arg[]): FieldFormat {
  const [dec, sep, neg, , currency, prepend] = args;
  const d = whole(dec, 20);
  const s = whole(sep, 4);
  const n = whole(neg, 3);
  if (args.length < 6 || d === null || s === null || n === null || typeof currency !== "string")
    return SCRIPT;
  return {
    f: "number",
    decimals: d,
    separators: s as 0 | 1 | 2 | 3 | 4,
    currency: currency === "" ? null : currency,
    ...(currency !== "" && (prepend === false || prepend === 0) ? { currencyAfter: true } : {}),
    negative: NEGATIVE[n] ?? "minus",
  };
}

type Reader = (args: readonly Arg[]) => FieldFormat;

/** AFPercent_Format(nDec, sepStyle). */
const percentFormat: Reader = ([first, second]) => {
  const d = whole(first, 20);
  const s = whole(second, 4);
  return d === null || s === null
    ? SCRIPT
    : { f: "percent", decimals: d, separators: s as 0 | 1 | 2 | 3 | 4 };
};
const patterned =
  (f: "date" | "time"): Reader =>
  ([first]) => {
    const p = pattern(first);
    return p === null ? SCRIPT : { f, pattern: p };
  };
const indexed =
  (f: "date" | "time", table: readonly string[]): Reader =>
  ([first]) => {
    const p = table[whole(first, 99) ?? -1];
    return p === undefined ? SCRIPT : { f, pattern: p };
  };
const special: Reader = ([first]) => {
  const f = SPECIAL[whole(first, 99) ?? -1];
  return f === undefined ? SCRIPT : { f };
};
const masked: Reader = ([first]) => {
  const mask = pattern(first);
  return mask === null ? SCRIPT : { f: "mask", mask };
};

/** Each format function by name, read by its arguments; one whose arguments are not what it takes is a script. */
const READERS: Readonly<Record<string, Reader>> = {
  AFNumber_Format: numberFormat,
  AFNumber_Keystroke: numberFormat,
  AFPercent_Format: percentFormat,
  AFPercent_Keystroke: percentFormat,
  AFDate_FormatEx: patterned("date"),
  AFDate_KeystrokeEx: patterned("date"),
  AFTime_FormatEx: patterned("time"),
  AFTime_KeystrokeEx: patterned("time"),
  AFDate_Format: indexed("date", DATE_PATTERNS),
  AFDate_Keystroke: indexed("date", DATE_PATTERNS),
  AFTime_Format: indexed("time", TIME_PATTERNS),
  AFTime_Keystroke: indexed("time", TIME_PATTERNS),
  AFSpecial_Format: special,
  AFSpecial_Keystroke: special,
  AFSpecial_KeystrokeEx: masked,
};

/**
 * The format of a field from its /AA /F (format) and /K (keystroke) scripts: the format script's call when it is one,
 * else the keystroke script's; a script that is no single AF format call is `script`; no script at all is null.
 */
export function formatOf(format: string | null, keystroke: string | null): FieldFormat | null {
  if (format === null && keystroke === null) return null;
  for (const js of [format, keystroke]) {
    if (js === null) continue;
    const call = soleCall(js);
    const read = call === null ? undefined : READERS[call.name];
    if (read !== undefined && call !== null) return read(call.args);
  }
  return { f: "script" };
}

export type SimpleFn = "SUM" | "PRD" | "AVG" | "MIN" | "MAX";
const FNS = new Set<string>(["SUM", "PRD", "AVG", "MIN", "MAX"]);

/** A calculation script as AFSimple_Calculate's function and field names, or a script with the names it quotes. */
export type CalcRead =
  | { readonly kind: "simple"; readonly fn: SimpleFn; readonly names: readonly string[] }
  | { readonly kind: "script"; readonly quoted: readonly string[] };

export function calcOf(js: string): CalcRead {
  const call = soleCall(js);
  if (call?.name === "AFSimple_Calculate" && call.args.length === 2) {
    const [fn, list] = call.args;
    const names =
      typeof list === "string" ? list.split(",") : Array.isArray(list) ? [...list] : null;
    if (typeof fn === "string" && FNS.has(fn) && names !== null)
      return {
        kind: "simple",
        fn: fn as SimpleFn,
        names: names.map((n) => n.trim()).filter((n) => n !== ""),
      };
  }
  const quoted = [...js.matchAll(/"((?:[^"\\]|\\.)*)"|'((?:[^'\\]|\\.)*)'/gu)].map((m) =>
    unescape(m[1] ?? m[2] ?? ""),
  );
  return { kind: "script", quoted };
}

/** An action's JavaScript: /JS as a string or a stream; null for an action of another type. */
export function scriptOf(doc: ObjectDoc, action: PdfValue | null): string | null {
  const a = dictOf(action);
  if (a === null) return null;
  const s = resolve(doc, a.get("S"));
  if (s?.t !== "name" || s.v !== "JavaScript") return null;
  const raw = a.get("JS");
  const js = resolve(doc, raw);
  if (js?.t === "str") return textString(js.v);
  if (js?.t === "stream" && raw?.t === "ref") {
    const data = doc.decoded(raw.v);
    return data instanceof Uint8Array ? textString(data) : null;
  }
  return null;
}

/** The field's additional-actions scripts by trigger: /F format, /K keystroke, /C calculate. */
export function fieldScripts(
  doc: ObjectDoc,
  field: PdfValue,
): { readonly f: string | null; readonly k: string | null; readonly c: string | null } {
  const aa = at(doc, field, "AA");
  return {
    f: scriptOf(doc, at(doc, aa, "F")),
    k: scriptOf(doc, at(doc, aa, "K")),
    c: scriptOf(doc, at(doc, aa, "C")),
  };
}
