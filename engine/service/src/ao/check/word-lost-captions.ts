// A sentence that sends its reader to a table or a figure whose number no caption of the file has, though it has others:
// one was taken out, or the captions were numbered anew. Another paper's table is meant where the words say whose.
import type { OpenDocument } from "@agentic-office/contracts";
import { fieldsIn } from "./word-fields.ts";
import { wordRead, type WordRead } from "./word-read.ts";
import { wordsAt } from "./word-tokens.ts";

const OF = "Table|Figure|Chart|Tabelle|Abbildung|Tableau|Tabla|Tabell|Figur|Tabel|Tabela|Figura";
const CAPTION = new RegExp(`^(${OF}|Fig\\.)\\s(\\d{1,3})(?=[a-z]?(?:\\s?[:.–—|-](?!\\d)|\\s+\\p{Lu}|$))`, "u");
const NAMED = new RegExp(`(?<![\\p{L}\\p{N}-])(${OF})\\s(\\d{1,3})(?![\\p{L}\\p{N}]|[.,–-]\\d)`, "gu");
/** Words after a number by which it is another paper's, and before it: "the maker's Table 7", "Eurocode 2 Table 7". */
const ELSEWHERE = /^\s(?:(?:of|in|from|to|on|at|under|von|aus|im|der|des|du|de|dans|del|av|af|van|uit)\b|\(\p{Lu})/u;
const WHOSE = /(?:['’]s?|\b(?:its|their|his|her|your)|(?<!^|[.!?:]\s)\p{Lu}[^\s]*|\p{Lu}[^\s]*\p{Lu}[^\s]*|\d[^\s]*)\s$/u;
/** Another text that the sentence names before it: "the handbook that came with the paint (Table 3)". */
const TEXT = /(?<!\b(?:this|our)\s(?:\p{L}+\s)?)\b(?:handbook|manual|guide|book|leaflet|brochure|paper|study|standard|report|directive|regulations?)\b[^;:]*[(,]\s?(?:see\s)?$/iu;
const SENTENCE = /(?<=[.!?])\s+(?=\p{Lu})/u;

export interface LostCaption {
  /** "Table 2". */
  readonly named: string;
  readonly sentence: string;
  /** What it is, "Table", and the numbers of those there are: none in a file that has no such caption. */
  readonly of: string;
  readonly has: readonly number[];
}

/** The numbers of all captions, by their word, in the text and its boxes, and those that a pending change takes out. */
function captionsOf(r: WordRead): Map<string, Set<number>> {
  const out = new Map<string, Set<number>>();
  const lines = r.view.wdoc.stories.flatMap(({ named: n }) => {
    const at = Array.from({ length: n.t.count }, (_, i) => i).filter((i) => n.name[i] === "w:p");
    return at.flatMap((i) => [wordsAt(n, i), wordsAt(n, i, "w:delText")]);
  });
  for (const words of [...lines, ...r.paras.flatMap((p) => (p.label === null ? [] : [`${p.label.trim()} ${p.said}`]))]) {
    const [, word = "", number] = CAPTION.exec(words) ?? [];
    const of = word === "Fig." ? "Figure" : word;
    if (number !== undefined) out.set(of, (out.get(of) ?? new Set()).add(Number(number)));
  }
  return out;
}
/** Whether Word has yet to number a caption: its field shows nothing in the file. */
const isUncounted = (r: WordRead): boolean => r.view.wdoc.stories.some(({ named }) => fieldsIn(named).some((f) => f.name === "SEQ" && f.shows === ""));

/** Each sentence that names one, and every such sentence of a file without captions. */
export function lostCaptions(doc: OpenDocument): LostCaption[] {
  const r = wordRead(doc);
  if (isUncounted(r)) return [];
  const captions = captionsOf(r);
  return r.paras.flatMap((p) => {
    if (CAPTION.test(p.said)) return [];
    return p.said.split(SENTENCE).flatMap((sentence) =>
      [...sentence.matchAll(NAMED)].flatMap((m): LostCaption[] => {
        const [named, of = "", number] = m;
        const has = captions.get(of) ?? new Set<number>();
        if (has.has(Number(number))) return [];
        const front = sentence.slice(0, m.index);
        if (WHOSE.test(front) || TEXT.test(front) || ELSEWHERE.test(sentence.slice(m.index + named.length))) return [];
        return [{ named, sentence, of, has: [...has].sort((a, b) => a - b) }];
      }),
    );
  });
}
