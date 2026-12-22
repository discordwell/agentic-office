// The error a program prints where a field of a Word file finds nothing to show: "Error! Bookmark not defined.", in the
// language of the program that wrote it. A field that can show only a number is judged by its own result, whatever the
// language: a word and an exclamation mark are none. One that shows words is, where they open as such an error does.
import type { OpenDocument } from "@agentic-office/contracts";
import { attr, outermost, viewOf, type Named } from "../../core/index.ts";
import { bookmarkOf, fieldsIn, type Field } from "./word-fields.ts";
import { copied, over, spaced, tokensOf, wordsAt } from "./word-tokens.ts";

/** The word such an error opens with, in the languages of Word and LibreOffice. */
const WORD =
  "Error|Fehler|Erreur|Errore|Erro|Fout|Fe(?:il|jl|l)|Virhe|Błąd|Chyba|Ошибка|Помилка|Грешка|Greška|Napaka|Hata|Hiba|Σφάλμα|Eroare|错误|錯誤|エラー|오류";
const OPENS = new RegExp(`^¡?(?:${WORD})\\s?[!！]\\s*\\p{L}`, "u");
/** LibreOffice's, "Error: Reference source not found", which a heading may open as too. */
const CALMER = new RegExp(`^(?:${WORD})\\s?[:：]\\s*\\p{L}`, "u");
/** Any language's: a word, an exclamation mark and more words; or a formula's own, "!Syntax Error". */
const EXCLAIMS = /^¡?\p{L}+\s?[!！]\s*\p{L}|^!\p{L}/u;
/** Fields that show a number and nothing else. */
const NUMBERS: ReadonlySet<string> = new Set(["PAGEREF", "NOTEREF", "SEQ", "PAGE", "NUMPAGES", "SECTIONPAGES", "SECTION", "="]);
/** Fields whose result holds other fields, which are judged by themselves. */
const HOLDERS: ReadonlySet<string> = new Set(["TOC", "HYPERLINK", "IF", "QUOTE"]);

/** The errors whole, as they stand in a file whose fields were made plain words. */
const SENTENCES = [
  "Error! Bookmark not defined.",
  "Error! Reference source not found.",
  "Error! No text of specified style in document.",
  "Error! Unknown document property name.",
  "Error! Not a valid link.",
  "Error! Filename not specified.",
  "Error: Reference source not found",
  "Fehler! Textmarke nicht definiert.",
  "Fehler! Verweisquelle konnte nicht gefunden werden.",
  "Erreur ! Signet non défini.",
  "Erreur ! Source du renvoi introuvable.",
  "¡Error! Marcador no definido.",
  "¡Error! No se encuentra el origen de la referencia.",
  "Fout! Bladwijzer niet gedefinieerd.",
  "Fout! Verwijzingsbron niet gevonden.",
] as const;
const escaped = (t: string): string => t.replace(/[.*+?^${}()|[\]\\]/gu, "\\$&");
const WHOLE = new RegExp(SENTENCES.map(escaped).join("|"), "gu");
const TAIL = new RegExp(`\\s¡?(?:${WORD})\\s?[!！]\\s*\\p{L}.*$`, "u");

/** A contents list's entry without the error that stands for its page. */
export const withoutError = (words: string): string => words.replace(TAIL, "");

/** The error a field shows, or null. `lost`: whether the place its code names is not in the file. */
export function errorOf(f: Field, lost: boolean): string | null {
  const number = NUMBERS.has(f.name) || f.name.startsWith("=");
  const says = OPENS.test(f.shows) || (number && EXCLAIMS.test(f.shows)) || ((number || (lost && f.name === "REF")) && CALMER.test(f.shows));
  return says && !HOLDERS.has(f.name) ? f.shows : null;
}

export interface ErrorText {
  readonly text: string;
  /** What holds it: a contents list, a reference or another field, or plain words. */
  readonly of: "list" | "field" | "words";
  readonly in: "text" | "header" | "note";
  /** The rest of its paragraph's words. */
  readonly beside: string;
}

/** A paragraph that speaks of the error, as a guide to Word does, or quotes it. */
const ABOUT = /\b(?:Word|F9|fields?)\b|["“„«'‘]\s*¡?(?:Error|Fehler|Erreur|Fout)/u;

function errorsIn(n: Named, at: ErrorText["in"], marks: ReadonlySet<string>): ErrorText[] {
  const out: ErrorText[] = [];
  const held = new Map<number, string[]>();
  for (const f of fieldsIn(n)) {
    const text = errorOf(f, !marks.has(bookmarkOf(f) ?? ""));
    if (text === null || copied(n, f.at)) continue;
    const p = over(n, f.at, "w:p");
    held.set(p, [...(held.get(p) ?? []), text]);
    out.push({ text, of: f.within === "TOC" ? "list" : "field", in: at, beside: spaced(wordsAt(n, p).replace(text, " ")) });
  }
  for (const p of tokensOf(n, "w:p")) {
    const words = wordsAt(n, p);
    if (ABOUT.test(words)) continue;
    const of = held.get(p) ?? [];
    for (const m of words.matchAll(WHOLE)) {
      const k = of.indexOf(m[0]);
      if (k >= 0) of.splice(k, 1);
      else out.push({ text: m[0], of: "words", in: at, beside: spaced(words.replace(m[0], " ")) });
    }
  }
  return out;
}

/** Every error the file prints in place of a number or words, in reading order. */
export function errorTexts(doc: OpenDocument): ErrorText[] {
  const seen = new Set<Named>();
  const { stories } = viewOf(doc).wdoc;
  const marks = new Set(stories.flatMap(({ named: n }) => outermost(n, n.t.root, "w:bookmarkStart").map((b) => attr(n, b, "w", "name") ?? "")));
  return stories.flatMap((s) => {
    if (seen.has(s.named)) return [];
    seen.add(s.named);
    return errorsIn(s.named, s.scope === "body" ? "text" : /^(?:hdr|ftr)/u.test(s.scope) ? "header" : "note", marks);
  });
}
