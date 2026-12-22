// A paragraph's automatic numbering, as a write asks for it: the number its list starts with, in the form it is drawn,
// "1.", "1)", "a." or "a)" (ECMA-376 21.1.2.4.1, a:buAutoNum). PowerPoint counts a list from its paragraphs' common
// startAt, so each states it. The number is drawn in the theme's heading face, as PowerPoint writes a numbered list,
// since the level's own bullet face may be a face of signs; numbering taken off takes that face with it.
import type { LinkSpan } from "@agentic-office/contracts/marks";
import type { MarkSpan } from "@agentic-office/types";
import { A } from "../pml/xml.ts";
import { BULLETS, PPR_KIDS, withKid, type El } from "./el.ts";

export interface Numbering {
  /** An ST_TextAutonumberScheme. */
  readonly scheme: string;
  readonly startAt: number;
}

const SCHEMES: Readonly<Record<string, string>> = {
  "1.": "arabicPeriod",
  "1)": "arabicParenR",
  "a.": "alphaLcPeriod",
  "a)": "alphaLcParenR",
};

/** The numbering whose list starts with this number; null for a bullet's character or "none". */
export function numberingOf(bullet: string): Numbering | null {
  const m = /^(?:([1-9]\d{0,2})|([a-z]))([.)])$/u.exec(bullet);
  if (m === null) return null;
  const [, digits, letter = "", end = ""] = m;
  const scheme = SCHEMES[`${digits === undefined ? "a" : "1"}${end}`] ?? "";
  return { scheme, startAt: digits === undefined ? letter.charCodeAt(0) - 96 : Number(digits) };
}

/** The a:pPr numbered so. */
export function numbered(pPr: El, n: Numbering, pfx: string): El {
  const start = n.startAt === 1 ? "" : ` startAt="${n.startAt}"`;
  const face = { local: "buFont", xml: `<${pfx}buFont typeface="+mj-lt"/>` };
  const auto = { local: "buAutoNum", xml: `<${pfx}buAutoNum type="${n.scheme}"${start}/>` };
  return withKid(withKid(pPr, ["buFontTx", "buFont"], A, face, PPR_KIDS), BULLETS, A, auto, PPR_KIDS);
}

/** The a:pPr without the numbering it states and the theme face its numbers are drawn in; `pPr` itself with neither. */
export function unnumbered(pPr: El): El {
  const own = (local: string): string | undefined =>
    pPr.kids.find((k) => k.ns === A && k.local === local)?.xml;
  if (own("buAutoNum") === undefined) return pPr;
  const out = withKid(pPr, ["buAutoNum"], A, null, PPR_KIDS);
  return /\stypeface="\+/u.test(own("buFont") ?? "") ? withKid(out, ["buFont"], A, null, PPR_KIDS) : out;
}

/** A line's text, its marked spans and its links. */
export interface Words {
  readonly text: string;
  readonly marks: readonly MarkSpan[];
  readonly links: readonly LinkSpan[];
}

const cutSpans = <S extends { readonly from: number; readonly to: number }>(
  spans: readonly S[],
  n: number,
): S[] =>
  spans
    .map((m) => ({ ...m, from: Math.max(0, m.from - n), to: Math.max(0, m.to - n) }))
    .filter((m) => m.to > m.from);

/** Marked text without its first `n` characters. */
export const cutStart = ({ text, marks, links }: Words, n: number): Words => ({
  text: text.slice(n),
  marks: cutSpans(marks, n),
  links: cutSpans(links, n),
});

/** A numbered line's words without the number typed before them. */
export const withoutNumber = (w: Words): Words =>
  cutStart(w, /^(?:[1-9]\d{0,2}|[a-z])[.)]\s+/u.exec(w.text)?.[0].length ?? 0);
