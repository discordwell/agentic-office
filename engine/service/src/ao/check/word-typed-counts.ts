// Headings and captions whose numbers somebody typed, and that count wrong: "2. Keys" twice, or a "Table 4" after
// "Table 2". A count may start anywhere, and start at 1 again in a new part; one that says a number twice in a row, or
// leaves some out, was put together from pieces.
import type { OpenDocument } from "@agentic-office/contracts";
import { fieldsIn } from "./word-fields.ts";
import { numberedByHand } from "./word-hand-heads.ts";
import { wordRead, type TextPara, type WordRead } from "./word-read.ts";
import { wordsAt } from "./word-tokens.ts";

export interface TypedCount {
  /** What is counted: "heading", or a caption's own word, "Table". */
  readonly of: string;
  /** Two that stand one after the other. */
  readonly before: string;
  readonly at: string;
  /** The first and the last number left out between them; null where both have one number. */
  readonly without: readonly [string, string] | null;
  /** The number of the later one. */
  readonly number: string;
}

/** Numbers from which on they are a count. */
const LEAST = 3;
const HEADING = /^(\d{1,2}(?:\.\d{1,2})*)[.):]?\s+(?=\p{L})/u;
const CAPTION = /^(Table|Figure|Fig\.|Chart|Exhibit|Tabelle|Abbildung|Tabell|Figur|Tableau|Tabla|Tabel|Tabela|Figura)\s(\d{1,3})(?=\s?[:.–—|-](?!\d)|\s+\p{Lu}|$)/u;

interface Counted {
  readonly number: string;
  readonly words: string;
  /** Whether a pending change takes the whole of it out: whoever accepts it numbers on. */
  readonly struck: boolean;
}
/** The numbers of one kind that stand side by side in it: "2.1" and "2.2", not "2.2" and "3.1". */
const under = (number: string): string => number.split(".").slice(0, -1).join(".");
const last = (number: string): number => Number(number.split(".").at(-1));

const isCaption = (p: TextPara): boolean => /caption|beschriftung|légende|bildetekst|epígrafe/iu.test(p.body?.style ?? "");

/** The numbered headings and captions, by what they count. */
function counted(r: WordRead): Map<string, Counted[]> {
  const body = r.view.wdoc.stories.find((s) => s.scope === "body")?.named;
  const out = new Map<string, Counted[]>();
  if (body === undefined) return out;
  // Fields count by themselves (word-refs.ts).
  const hasFields = fieldsIn(body).some((f) => f.name === "SEQ");
  const bold = numberedByHand(r);
  for (const p of r.paras) {
    const isHeading = (p.heading !== null && p.label === null) || bold.has(p);
    if (!isHeading && (hasFields || !isCaption(p))) continue;
    const struck = p.said === "";
    const words = struck ? wordsAt(body, p.para.at, "w:delText") : p.said;
    const [, of, number] = isHeading ? ["", "heading", HEADING.exec(words)?.[1]] : (CAPTION.exec(words) ?? []);
    if (of !== undefined && number !== undefined) out.set(of, [...(out.get(of) ?? []), { number, words, struck }]);
  }
  return out;
}

function offIn(of: string, all: readonly Counted[]): TypedCount[] {
  return [...Map.groupBy(all, (c) => under(c.number)).values()].flatMap((some): TypedCount[] => {
    if (some.length < LEAST) return [];
    return some.flatMap((at, i) => {
      const before = some[i - 1];
      if (before === undefined || last(at.number) === 1 || last(at.number) === last(before.number) + 1) return [];
      const [a, b] = [last(before.number), last(at.number)];
      if (b < a || at.struck || before.struck || at.words === before.words) return [];
      const numbered = (n: number): string => at.number.replace(/\d+$/u, String(n));
      return [{ of, before: before.words, at: at.words, number: at.number, without: a === b ? null : [numbered(a + 1), numbered(b - 1)] }];
    });
  });
}

/** The typed counts of a Word file that say a number twice in a row or leave some out. */
export const typedCounts = (doc: OpenDocument): TypedCount[] => [...counted(wordRead(doc))].flatMap(([of, all]) => offIn(of, all));
