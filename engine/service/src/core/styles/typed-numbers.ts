// A new numbered list numbered the way its first number was typed: "a)", "(i)", "A.", "1)", as Word's AutoFormat As
// You Type makes one from such a number typed at a paragraph's start (Options, Proofing, AutoCorrect Options,
// AutoFormat As You Type, Automatic numbered lists). The level takes the number's format (ECMA-376 17.18.59) and the
// signs around it as its lvlText; it starts at the number typed, so a list typed from c) goes on from c (inference).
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

const FORMATS: readonly TypedNumbers["fmt"][] = [
  "decimal",
  "lowerLetter",
  "upperLetter",
  "lowerRoman",
  "upperRoman",
];
const TEXTS = ["%.", "%)", "(%)"];

/**
 * Where a list numbered as typed goes above the numbering part's highest ids, past the plain kinds' 1 and 2: one place
 * per form and start, so two new lists of one call typed differently are two lists, and one typed alike is one.
 */
export const typedOffset = (t: TypedNumbers): number =>
  3 + (t.start * FORMATS.length + FORMATS.indexOf(t.fmt)) * TEXTS.length + TEXTS.indexOf(t.text);

/**
 * A definition's levels, as markup, with level `level` numbered as typed: its start, its format and its text
 * replaced, in the order CT_Lvl takes them (start and numFmt first, lvlText before lvlJc, pPr and rPr).
 */
export function withTypedNumbers(levels: string, level: number, t: TypedNumbers): string {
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
    const text = `<${p}lvlText ${p}val="${t.text.replace("%", `%${level + 1}`)}"/>`;
    const at = kept.search(new RegExp(`<${p}(?:lvlPicBulletId|legacy|lvlJc|pPr|rPr)\\b`, "u"));
    const body = at < 0 ? `${kept}${text}` : `${kept.slice(0, at)}${text}${kept.slice(at)}`;
    return `${open}${head}${body}</${p}lvl>`;
  });
}
