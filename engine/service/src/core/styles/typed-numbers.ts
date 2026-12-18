// A new numbered list numbered the way its first number was typed: "a)", "(i)", "A.", "1)", as Word's AutoFormat As
// You Type makes one from such a number typed at a paragraph's start (Options, Proofing, AutoCorrect Options,
// AutoFormat As You Type, Automatic numbered lists). The level takes the number's format (ECMA-376 17.18.59) and the
// signs around it as its lvlText; it starts at the number typed, so a list typed from c) goes on from c (inference).
import { escapeAttribute } from "../xml/index.ts";

export interface TypedNumbers {
  readonly fmt: "decimal" | "lowerLetter" | "upperLetter" | "lowerRoman" | "upperRoman";
  /** The level's text with "%" where its number goes: "%)", "(%)", "%.". */
  readonly text: string;
  readonly start: number;
}

const FORM = /^(\(?)([0-9]{1,3}|[a-z]|[A-Z]|[ivxlcdm]{2,7}|[IVXLCDM]{2,7})([.)])$/u;
const ROMAN: Readonly<Record<string, number>> = {
  i: 1,
  v: 5,
  x: 10,
  l: 50,
  c: 100,
  d: 500,
  m: 1000,
};

function romanValue(s: string): number {
  const v = [...s.toLowerCase()].map((c) => ROMAN[c] ?? 0);
  return v.reduce((n, x, k) => n + (x < (v[k + 1] ?? 0) ? -x : x), 0);
}

/**
 * A typed first number's form; null for any other text, or a "(" with no ")". A lone i is roman, as a list that
 * starts at i is; any other lone letter is a letter.
 */
export function typedNumbers(label: string): TypedNumbers | null {
  const m = FORM.exec(label);
  const [open, n, close] = [m?.[1] ?? "", m?.[2] ?? "", m?.[3] ?? ""];
  if (m === null || (open === "(" && close !== ")")) return null;
  const text = `${open}%${close}`;
  if (/^[0-9]+$/u.test(n)) return { fmt: "decimal", text, start: Number(n) };
  const upper = n === n.toUpperCase();
  if (n.length > 1 || n.toLowerCase() === "i")
    return { fmt: upper ? "upperRoman" : "lowerRoman", text, start: romanValue(n) };
  const start = n.toLowerCase().charCodeAt(0) - 0x60;
  return { fmt: upper ? "upperLetter" : "lowerLetter", text, start };
}

/** One level of a multi-level list as typed: its w:lvlText, "C%1.%2", and its first number. */
export interface OutlineLevel {
  readonly text: string;
  readonly start: number;
}

/** A clause number: a prefix of letters, a word and a space, or a letter and a dot; parts joined by dots; an end. */
const CLAUSE = /^((?:[A-Za-z]+(?:\. ?| )?)?)([1-9][0-9]{0,2}(?:\.[1-9][0-9]{0,2}){0,8})([.)]?)$/u;

/** A clause number's prefix, parts and end; null for any other text. */
export function clauseNumber(
  label: string,
): { readonly prefix: string; readonly parts: readonly number[]; readonly end: string } | null {
  const m = CLAUSE.exec(label);
  if (m === null) return null;
  return { prefix: m[1] ?? "", parts: (m[2] ?? "").split(".").map(Number), end: m[3] ?? "" };
}

/**
 * The nine levels of a multi-level list from the first number typed at each level (SetList.outline): level k's text is
 * its prefix, %1 to %(k+1) joined by dots, and its end, a level past those typed in the last one's form; the first level
 * starts at its number, every other at its own. null when a number does not have its level's parts or another prefix.
 */
export function outlineLevels(typed: readonly string[]): OutlineLevel[] | null {
  const read = typed.map(clauseNumber);
  const first = read[0];
  if (first === undefined || first === null) return null;
  const fits = read.every(
    (r, k) => r !== null && r.prefix === first.prefix && r.parts.length === k + 1,
  );
  if (!fits) return null;
  return Array.from({ length: 9 }, (_, k) => {
    const r = read[Math.min(k, read.length - 1)] ?? first;
    const parts = Array.from({ length: k + 1 }, (_, i) => `%${i + 1}`).join(".");
    const own = read[k];
    return {
      text: `${r.prefix}${parts}${r.end}`,
      start: own === undefined || own === null ? 1 : (own.parts[k] ?? 1),
    };
  });
}

/** A definition's levels with each level numbered decimal in its outline text, from its start. */
export const withOutline = (levels: string, outline: readonly OutlineLevel[]): string =>
  outline.reduce(
    (xml, o, k) => withNumber(xml, k, { start: o.start, fmt: "decimal", text: o.text }),
    levels,
  );

/**
 * A definition's levels, as markup, with level `level` numbered as typed: its start, its format and its text
 * replaced, in the order CT_Lvl takes them (start and numFmt first, lvlText before lvlJc, pPr and rPr).
 */
export const withTypedNumbers = (levels: string, level: number, t: TypedNumbers): string =>
  withNumber(levels, level, { ...t, text: t.text.replace("%", `%${level + 1}`) });

/** A level's start, format and w:lvlText (`text` as written) replaced, the rest of the level kept. */
export function withNumber(
  levels: string,
  level: number,
  t: { readonly start: number; readonly fmt: string; readonly text: string },
): string {
  const lvl = new RegExp(`<(\\w+:)lvl\\b[^>]*\\bilvl="${level}"[^>]*>([\\s\\S]*?)</\\1lvl>`, "u");
  return levels.replace(lvl, (whole: string, p: string, inner: string) => {
    const open = whole.slice(0, whole.length - inner.length - `</${p}lvl>`.length);
    const kept = inner.replace(
      new RegExp(
        `<${p}(?:start|numFmt|lvlText)\\b[^>]*?(?:/>|>[\\s\\S]*?</${p}(?:start|numFmt|lvlText)>)`,
        "gu",
      ),
      "",
    );
    const head = `<${p}start ${p}val="${t.start}"/><${p}numFmt ${p}val="${t.fmt}"/>`;
    const text = `<${p}lvlText ${p}val="${escapeAttribute(t.text, '"')}"/>`;
    const at = kept.search(new RegExp(`<${p}(?:lvlPicBulletId|legacy|lvlJc|pPr|rPr)\\b`, "u"));
    const body = at < 0 ? `${kept}${text}` : `${kept.slice(0, at)}${text}${kept.slice(at)}`;
    return `${open}${head}${body}</${p}lvl>`;
  });
}
