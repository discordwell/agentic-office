// The languages a deck's text is marked in, and where: deck.md names each with its slides and notes, so a language set
// by its line is checked without the package.
import type { DeckModel, PieceModel, TextBody } from "@agentic-office/service/core/pml";
import { spans } from "../limit.ts";

type Xml = (part: string) => string;
type Span = TextBody["paragraphs"][number]["runs"][number]["src"];

export const langOf = (xml: Xml, span: Span): string | null =>
  /<(?:\w+:)?rPr\b[^>]*\blang="([^"]+)"/u.exec(xml(span.part).slice(span.from, span.to))?.[1] ??
  null;

const runsOf = (body: TextBody | null): TextBody["paragraphs"][number]["runs"] =>
  body?.paragraphs.flatMap((x) => x.runs) ?? [];

/** Each run's language in a body, math left out. */
const bodyLangs = (body: TextBody | null, xml: Xml): string[] =>
  runsOf(body).flatMap((r) => (r.kind === "math" ? [] : (langOf(xml, r.src) ?? [])));

/** Each run's language in the piece and its table's cells, its members left out. */
export function langsOf(p: PieceModel, xml: Xml): string[] {
  const cells = p.table?.rows.flatMap((r) => r.cells.map((c) => c.text)) ?? [];
  return [p.text, ...cells].flatMap((b) => bodyLangs(b, xml));
}

const deep = (ps: readonly PieceModel[]): PieceModel[] =>
  ps.flatMap((p) => [p, ...deep(p.children)]);

const slidesText = (ns: readonly number[]): string =>
  `slide${ns.length === 1 ? "" : "s"} ${spans(ns).replaceAll(",", ", ")}`;

/** deck.md's line of the languages the text is marked in, the most used first, each with its slides and notes. */
export function languagesLine(deck: DeckModel, xml: Xml): string {
  const runs = new Map<string, number>();
  const where = new Map<string, { slides: Set<number>; notes: Set<number> }>();
  const seen = (lang: string, n: number, notes: boolean): void => {
    runs.set(lang, (runs.get(lang) ?? 0) + 1);
    const w = where.get(lang) ?? { slides: new Set<number>(), notes: new Set<number>() };
    (notes ? w.notes : w.slides).add(n);
    where.set(lang, w);
  };
  deck.slides.forEach((s, i) => {
    for (const p of deep(s.pieces)) for (const l of langsOf(p, xml)) seen(l, i + 1, false);
    for (const l of bodyLangs(s.notes?.body ?? null, xml)) seen(l, i + 1, true);
  });
  if (runs.size === 0) return "The text's languages: none is marked on its words.";
  const parts = [...runs]
    .sort((a, b) => b[1] - a[1])
    .map(([lang]) => {
      const w = where.get(lang);
      const on = [
        ...(w === undefined || w.slides.size === 0 ? [] : [slidesText([...w.slides])]),
        ...(w === undefined || w.notes.size === 0
          ? []
          : [`the notes of ${slidesText([...w.notes])}`]),
      ];
      return `${lang} on ${on.join(" and ")}`;
    });
  return `The text's languages, by its words: ${parts.join("; ")}.`;
}
