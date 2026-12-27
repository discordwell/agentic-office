// Headings and captions whose numbers somebody typed, and that count wrong: "2. Keys" twice, or a "Table 4" after
// "Table 2". A count may start anywhere, and start at 1 again in a new part; one that says a number twice in a row, or
// leaves some out, was put together from pieces.
import type { OpenDocument } from "@agentic-office/contracts";
import { fieldsIn } from "./word-fields.ts";
import { numberedByHand } from "./word-hand-heads.ts";
import { wordRead, type TextPara, type WordRead } from "./word-read.ts";
import { wordsAt } from "./word-tokens.ts";

export interface TypedCount {
  /** What is counted: "heading", a heading's own word, "Appendix", or a caption's, "Table". */
  readonly of: string;
  readonly isCaption: boolean;
  /** Two that stand one after the other. */
  readonly before: string;
  readonly at: string;
  /** The first and the last number left out between them; null where both have one number. */
  readonly without: readonly [string, string] | null;
  /** The number of the later one. */
  readonly number: string;
}

/** Numbers from which on they are a count; of letters two are one. */
const LEAST = 3;
const HEADING = /^(\d{1,2}(?:\.\d{1,2})*)[.):]?\s+(?=[\p{L}([])/u;
/** A heading's own word before its number, "Appendix B: Costs", "Step 4. Paint". */
const LABELLED = /^(?:(Chapter|Part|Step|Phase|Kapitel|Teil|Schritt|Chapitre|Étape|Capítulo|Paso|Hoofdstuk|Stap|Steg|Trinn)\s(\d{1,2})|(Appendix|Annex|Attachment|Exhibit|Schedule|Anhang|Anlage|Annexe|Anexo|Bijlage|Bilaga|Bilag|Vedlegg)\s(\d{1,2}|\p{Lu}))(?=\s?[:.–—|-](?!\d)|\s+\p{Lu}|\s*$)/u;
const CAPTION = /^(Table|Figure|Fig\.|Chart|Exhibit|Tabelle|Abbildung|Tabell|Figur|Tableau|Tabla|Tabel|Tabela|Figura)\s(\d{1,3})(?=\s?[:.–—|-](?!\d)|\s+\p{Lu}|$)/u;

interface Counted {
  readonly number: string;
  readonly words: string;
  /** Whether a pending change takes the whole of it out: whoever accepts it numbers on. */
  readonly struck: boolean;
  readonly isCaption: boolean;
}
/** The numbers of one kind that stand side by side in it: "2.1" and "2.2", not "2.2" and "3.1". */
const under = (number: string): string => number.split(".").slice(0, -1).join(".");
/** Where a number stands among those of its kind; B is the second letter. */
const last = (number: string): number => (/^\p{Lu}$/u.test(number) ? (number.codePointAt(0) ?? 0) - 64 : Number(number.split(".").at(-1)));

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
    const plain = isHeading ? HEADING.exec(words)?.[1] : undefined;
    const [of, number] = plain !== undefined ? ["heading", plain] : ((isHeading ? LABELLED : CAPTION).exec(words)?.slice(1).filter((w) => w !== undefined) ?? []);
    if (of !== undefined && number !== undefined) out.set(of, [...(out.get(of) ?? []), { number, words, struck, isCaption: !isHeading }]);
  }
  return out;
}

function offIn(of: string, all: readonly Counted[]): TypedCount[] {
  return [...Map.groupBy(all, (c) => under(c.number)).values()].flatMap((some): TypedCount[] => {
    const isLettered = some.every((c) => /^\p{Lu}$/u.test(c.number));
    if (some.length < (isLettered ? 2 : LEAST)) return [];
    return some.flatMap((at, i) => {
      const before = some[i - 1];
      if (before === undefined || last(at.number) === 1 || last(at.number) === last(before.number) + 1) return [];
      const [a, b] = [last(before.number), last(at.number)];
      if (b < a || at.struck || before.struck || at.words === before.words) return [];
      const numbered = (n: number): string => (isLettered ? String.fromCodePoint(64 + n) : at.number.replace(/\d+$/u, String(n)));
      return [{ of, isCaption: at.isCaption, before: before.words, at: at.words, number: at.number, without: a === b ? null : [numbered(a + 1), numbered(b - 1)] }];
    });
  });
}

/** The typed counts of a Word file that say a number twice in a row or leave some out. */
export const typedCounts = (doc: OpenDocument): TypedCount[] => [...counted(wordRead(doc))].flatMap(([of, all]) => offIn(of, all));
