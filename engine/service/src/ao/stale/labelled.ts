// Places that begin with a label and a number, "Figure 2: The boats in May", "Appendix B: Costs", "Step 4. Paint": a
// caption whose number Word counts, or one that is typed; and the words by which a text names them.
import { NUMBER } from "../../folder/docx/diff/pointer-words.ts";
import type { Place } from "./places.ts";

export interface Labelled {
  readonly label: string;
  /** "3", "2-1", "B". */
  readonly number: string;
}

/** What a caption, or a part at a document's end, is called, with other forms of the word that texts use. */
const FORMS: Readonly<Record<string, string>> = {
  figure: "figures?|figs?\\.?",
  appendix: "appendix|appendices|app\\.",
  schedule: "schedules?|sched\\.",
  abbildung: "abbildung(?:en)?|abb\\.",
  tabelle: "tabellen?|tab\\.",
};
const CAPTIONS = "Figure|Table|Chart|Diagram|Exhibit|Map|Plate|Box|Appendix|Annex|Attachment|Schedule|Abbildung|Tabelle|Anhang|Anlage|Tableau|Annexe|Figura|Tabla|Tabela|Anexo|Figuur|Tabel|Bijlage|Figur|Tabell|Bilaga|Bilag|Vedlegg|Rysunek|Załącznik";
const PARTS =
  "Chapter|Section|Part|Step|Stage|Phase|Option|Question|Module|Lesson|Unit|Task|Activity|Article|Clause|Rule|Objective|Goal|Finding|Recommendation|Scenario|Example|Kapitel|Abschnitt|Teil|Schritt|Frage|Ziel|Chapitre|Partie|Étape|Objectif|Capítulo|Sección|Parte|Paso|Etapa|Passo|Opción|Hoofdstuk|Deel|Stap|Fase|Vraag|Kapittel|Avsnitt|Steg|Trinn|Afsnit|Trin|Rozdział|Krok|Etap";
const NUMBERED = String.raw`(?<number>\d{1,3}(?:[-.]\d{1,3})*|\p{Lu}(?:[-.]?\d{1,3})*)`;
const CAPTION = new RegExp(String.raw`^(?<label>${CAPTIONS})[ \u00a0]${NUMBERED}(?:\s*[:.|–—-](?=\s)|(?=\s+\p{Lu})|(?=\s*$))`, "u");
const PART = new RegExp(String.raw`^(?<label>${PARTS})[ \u00a0]${NUMBERED}(?:\s*[:.|–—-](?=\s)|(?=\s*$))`, "u");

/** Whether a label is that of a caption or an appendix, "Figure" and "Annex", and no "Option" or "Step". */
export const isCaptionLabel = (label: string): boolean => CAPTIONS.split("|").includes(label);

const read = new WeakMap<Place, RegExpExecArray | null>();
function typedIn(p: Place): RegExpExecArray | null {
  const { text, kind } = p;
  const known = read.get(p);
  if (known !== undefined) return known;
  const found = kind === "row" || kind === "running" || kind === "unseen" || kind === "aside" ? null : (CAPTION.exec(text) ?? PART.exec(text));
  read.set(p, found);
  return found;
}

export function labelledAs(p: Place): Labelled | null {
  if (p.caption !== undefined) return p.caption;
  const { label, number } = typedIn(p)?.groups ?? {};
  return label === undefined || number === undefined ? null : { label, number };
}

/** What a place says after its label and number. */
export function unlabelled(p: Place): string {
  const lead = p.caption?.label ?? typedIn(p)?.[0];
  return lead === undefined ? p.text : p.text.slice(lead.length).replace(/^[\s:.)–—-]+/u, "") || lead;
}

/** What a label's numbers look like. */
export const PLAIN: RegExp = /\d+(?:\.\d+)*/gu;
/** With its chapter's, "2-1", "A.3". */
const BY_CHAPTER = /(?:\d+|\p{Lu})(?:[-–.:]\d+)+/gu;
const LETTERS = /(?<!\p{L})\p{Lu}(?:[-.]?\d+)*(?![\p{L}\d])/gu;

/** How a text names what has a label, "Figures 2 and 3", "Appendix B", "Tabellene 1 til 3". */
export interface Naming {
  /** The label in its forms, a pattern. */
  readonly words: string;
  readonly number: RegExp;
  /** One number, as a part of a pattern. */
  readonly one: string;
  readonly flags: string;
}
/** The labels of a file, each with how a text names it. */
export function namingsIn(places: readonly Place[]): ReadonlyMap<string, Naming> {
  const by = Map.groupBy(places.flatMap((p) => labelledAs(p) ?? []), (c) => c.label);
  return new Map([...by].map(([label, all]) => [label, namingOf(label, all.map((c) => c.number))]));
}

/** "[Aa]ppendix": where the numbers are letters, "Appendix a" names none, so only the word itself may start small. */
const eitherCase = (words: string): string => words.replace(/^\p{L}/u, (c) => `[${c.toUpperCase()}${c.toLowerCase()}]`);

function namingOf(label: string, numbers: readonly string[]): Naming {
  const forms = (FORMS[label.toLowerCase()] ?? `${label.replaceAll(".", "\\.")}\\p{L}{0,3}`).split("|");
  if (numbers.some((n) => /^\p{Lu}$/u.test(n))) return { words: `(?:${forms.map(eitherCase).join("|")})`, number: LETTERS, one: LETTERS.source, flags: "gu" };
  const words = `(?:${forms.join("|")})`;
  return numbers.every((n) => /^\d+$/u.test(n)) ? { words, number: PLAIN, one: NUMBER, flags: "giu" } : { words, number: BY_CHAPTER, one: BY_CHAPTER.source, flags: "giu" };
}
