// TEXT of a time by any code of its parts: "hh:mm", "[h]:mm", "dd/mm/yyyy hh:mm", "h:mm AM/PM", hh"h"mm. IronCalc 0.9.1
// takes "mm:ss" for the month and seconds, 07:00 stored a hair under for 6:59 and a time below zero for a text, "-16:00",
// where Excel gives #VALUE!, so ao hands it each part worked out from the whole seconds of the value, which Excel rounds
// to before it shows a part, and joined. An m is minutes next after an hour or next before a second, else the month
// (ECMA-376 part 1, 18.8.31).
import { soleToken } from "../formula/calls.ts";
import { callsOf, functionName, tokenizeFormula } from "../formula/index.ts";
import { dayPart, quoted } from "./early-dates.ts";

type Piece =
  | { readonly k: "elapsed" | "hour" | "minute" | "second" | "date"; readonly code: string }
  | { readonly k: "half" }
  | { readonly k: "words"; readonly text: string };

const TOKEN =
  /\[(?:h{1,2}|m{1,2}|s{1,2})\]|h{1,2}(?!h)|s{1,2}(?!s)|AM\/PM|d{1,4}(?!d)|m{1,4}(?!m)|y{4}(?!y)|y{2}(?!y)|"[^"]*"|\\.|[ /.,:-]/iuy;

function pieceOf(token: string): Piece | null {
  const lc = token.toLowerCase();
  if (lc === "am/pm") return token === "AM/PM" ? { k: "half" } : null;
  if (lc.startsWith("[")) return { k: "elapsed", code: lc.slice(1, -1) };
  if (token.startsWith('"')) return { k: "words", text: token.slice(1, -1) };
  if (token.startsWith("\\")) return { k: "words", text: token.slice(1) };
  if (lc.startsWith("h")) return { k: "hour", code: lc };
  if (lc.startsWith("s")) return { k: "second", code: lc };
  return /^[dmy]/u.test(lc) ? { k: "date", code: lc } : { k: "words", text: token };
}

const isHour = (p: Piece | undefined): boolean =>
  p?.k === "hour" || (p?.k === "elapsed" && p.code.startsWith("h"));
const isSecond = (p: Piece | undefined): boolean =>
  p?.k === "second" || (p?.k === "elapsed" && p.code.startsWith("s"));

/** Excel's built-in codes of a half day, which it takes in any case. */
const BUILT_IN_HALF = /^(h:mm(?::ss)? )am\/pm$/iu;

/** The code's pieces, each m read as minutes or the month; null for a code of no time, or of anything else. */
function piecesOf(written: string): readonly Piece[] | null {
  const code = written.replace(BUILT_IN_HALF, "$1AM/PM");
  const raw: Piece[] = [];
  TOKEN.lastIndex = 0;
  while (TOKEN.lastIndex < code.length) {
    const piece = pieceOf(TOKEN.exec(code)?.[0] ?? "?");
    if (piece === null || (piece.k === "words" && piece.text === "?")) return null;
    raw.push(piece);
  }
  const parts = raw.filter((p) => p.k !== "words" && p.k !== "half");
  const minutes = new Set(
    parts.filter(
      (p, i) =>
        p.k === "date" && /^m{1,2}$/u.test(p.code) && (isHour(parts[i - 1]) || isSecond(parts[i + 1])),
    ),
  );
  const out = raw.map((p): Piece =>
    p.k === "date" && minutes.has(p) ? { k: "minute", code: p.code } : p,
  );
  const timed = out.some((p) => p.k !== "words" && p.k !== "date");
  const mixed = out.some((p) => p.k === "elapsed") && out.some((p) => p.k === "date" || p.k === "half");
  return timed && !mixed ? out : null;
}

/** Whether TEXT stores a value for this time code. */
export const clockCode = (code: string): boolean => piecesOf(code) !== null;

/** The text TEXT shows for the number `x` in a time code clockCode takes, as a formula. */
export function clockText(x: string, code: string): string {
  const pieces = piecesOf(code) ?? [];
  const s = `ROUND((${x})*86400,0)`;
  const half = pieces.some((p) => p.k === "half");
  const hour = `MOD(INT(${s}/3600),24)`;
  const two = (n: string, c: string): string => `TEXT(${n},"${c.length === 2 ? "00" : "0"}")`;
  const shown = (p: Piece): string => {
    switch (p.k) {
      case "words":
        return quoted(p.text);
      case "half":
        return `IF(${hour}<12,"AM","PM")`;
      case "hour":
        return two(half ? `MOD(${hour}+11,12)+1` : hour, p.code);
      case "minute":
        return two(`MOD(INT(${s}/60),60)`, p.code);
      case "second":
        return two(`MOD(${s},60)`, p.code);
      case "elapsed":
        return two(`INT(${s}/${{ h: 3600, m: 60, s: 1 }[p.code.slice(0, 1)] ?? 1})`, p.code);
      case "date":
        return dayPart(`INT(${s}/86400)`, p.code);
    }
  };
  return `IF((${x})<0,#VALUE!,${pieces.map(shown).join("&")})`;
}

/** The first TEXT of a time in a formula, written for a shift that ends past midnight; null for a formula of none. */
export function pastMidnight(stored: string): string | null {
  const tokenized = tokenizeFormula(stored);
  if (!tokenized.ok) return null;
  const { list, text } = tokenized.tokens;
  for (const call of callsOf(list)) {
    const func = list[call.func];
    const [value, format] = call.args;
    if (func?.kind !== "func" || functionName(func.name) !== "TEXT") continue;
    if (value === undefined || format === undefined) continue;
    const code = list[soleToken(list, format) ?? -1];
    const [first, last] = [list[value[0]], list[value[1] - 1]];
    if (code?.kind !== "string" || first === undefined || last === undefined) continue;
    if (list.slice(...value).some((k) => k.kind === "string")) continue;
    const written = text.slice(code.start, code.end);
    if (!clockCode(written.slice(1, -1).replaceAll('""', '"'))) continue;
    return `TEXT(MOD(${text.slice(first.start, last.end)},1),${written})`;
  }
  return null;
}
