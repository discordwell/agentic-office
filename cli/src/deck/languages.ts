// The languages a deck's text is marked in, and where: deck.md names each with its slides and notes, so a language set
// by its line is checked without the package, and the receipt of a language set names the words that stay in another.
import { readFileSync } from "node:fs";
import { DEFAULT_LIMITS, openPackage, partXml } from "@agentic-office/service/core";
import {
  readDeck,
  slideParts,
  wordsByLanguage,
  type DeckModel,
  type PieceModel,
  type TextBody,
} from "@agentic-office/service/core/pml";
import { spans } from "../limit.ts";
import type { Change } from "./change.ts";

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

/** The words of the deck at `path` marked in another language than `lang`, and how to mark them in it too; "" for none. */
function inOthers(path: string, lang: string): string {
  const opened = openPackage(new Uint8Array(readFileSync(path)), DEFAULT_LIMITS, ["presentation"]);
  const deck = opened.ok ? readDeck(opened.doc) : null;
  if (!opened.ok || deck?.ok !== true) return "";
  const words = wordsByLanguage(slideParts(deck.model), (part) => {
    const read = partXml(opened.doc, part);
    return read?.ok === true ? read.xml.tokens : undefined;
  });
  const others = [...words]
    .filter(([tag]) => tag !== lang)
    .map(([tag, x], i) => {
      const n = `${x.words} ${i > 0 ? "" : x.words === 1 ? "word stays " : "words stay "}`;
      return `${n}marked ${tag}, on ${slidesText([...x.slides].sort((a, b) => a - b))}`;
    });
  if (others.length === 0) return "";
  return `${others.join("; ")}: to mark every word ${lang}, write \`language: ${lang}, all words\``;
}

/** Written changes told with the words that stay in another language than the one deck.md's line set. */
export const languagesTold = (path: string, written: readonly Change[]): readonly Change[] =>
  written.map((c) => {
    const lang = (c.op.file as { readonly language?: string } | undefined)?.language;
    const then = c.tool !== "deck.style" || lang === undefined ? "" : inOthers(path, lang);
    return then === "" ? c : { ...c, then };
  });
