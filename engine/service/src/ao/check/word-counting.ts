// A numbered list that goes on counting under a new heading: steps 1 to 11 under "Opening checks", and "Closing checks"
// starts at 12, as every list of one numbered style does where a script never starts one anew. Some files number through
// on purpose, a contract's clauses, minutes, the questions of a form: their words call an item by its number, their items
// ask, or are all the text there is under the headings.
import type { OpenDocument } from "@agentic-office/contracts";
import { attr } from "../../core/index.ts";
import { TOKEN } from "../../core/xml/index.ts";
import { fieldsIn } from "./word-fields.ts";
import { wordRead, type TextPara, type WordRead } from "./word-read.ts";

/** The first item under a heading of a list that began under another. */
export interface CountedOn {
  readonly heading: string;
  readonly number: number;
  /** Its words. */
  readonly item: string;
}

interface Item {
  readonly p: TextPara;
  readonly number: number;
  /** The paragraph of the heading it stands under; null before the first. */
  readonly under: TextPara | null;
}

const COUNT = /^(\d{1,3})[.):]?$/u;
/** What a text calls an item of a list by, before its number. */
const CALLED =
  /(?:\b(?:steps?|items?|points?|questions?|clauses?|paragraphs?|paras?|sections?|rules?|tasks?|checks?|actions?|numbers?|nos?|articles?|requirements?|punkt\p{L}*|trinn|steg|spørsmål|schritt\p{L}*|frage\p{L}*|ziffer|nummer|nr|absatz|étapes?|articles?|numéros?|pasos?|puntos?|preguntas?|cláusulas?|stap\p{L}*|vraag|fråga|trin|spørgsmål|passo|domanda)\.?|§|#)\s*(\d{1,3})(?:\s*(?:[-–,]|to|and|or|og|und|et|y|en|och)\s*(\d{1,3}))*(?![\d:%]|[.,]\d)/giu;
const GOES_ON = /\bcont(?:inued|'d|d|\.)|\bforts\b|\bsuite\b/iu;
/** Words of an item from which it is a numbered paragraph, not a step. */
const PARAGRAPH = 25;
/** What a clause or a minute opens with, as a step told to a person does not: "The rent is …", "They keep …". */
const STATES =
  /^(?:the|an?|this|these|they|it|he|she|we|you|each|every|any|no|all|if|where|there|der|die|das|ein|eine|es|sie|wir|jede[rs]?|le|la|les|l['’]\p{L}+|une?|il|elle|ils|chaque|el|los|las|una?|den|det|de|en|ei|et|han|hun|vi|du|dersom|hvis|het|een|ze|o|os|as|uma?|lo|gli|i)\s/iu;

const wordsOf = (p: TextPara): number => p.said.split(" ").length;

/** The numbered items of the outermost level, in reading order, each with the heading over it. */
function itemsOf(r: WordRead): Item[] {
  let under: TextPara | null = null;
  return r.paras.flatMap((p): Item[] => {
    if (p.heading !== null) {
      if (p.said !== "") under = p;
      return [];
    }
    const number = COUNT.exec((p.label ?? "").trim())?.[1];
    return number === undefined || p.body?.list?.level !== 0 || p.cell ? [] : [{ p, number: Number(number), under }];
  });
}

/** Whether the words or a reference of the text call an item from `from` on by its number. */
function called(r: WordRead, items: readonly Item[], from: number): boolean {
  const top = Math.max(...items.map((i) => i.number));
  const those = (t: string): boolean => [...t.matchAll(CALLED)].some((m) => (m[0].match(/\d+/gu) ?? []).some((d) => Number(d) >= from && Number(d) <= top));
  if (r.paras.some((p) => those(p.said))) return true;
  const body = r.view.wdoc.stories.find((s) => s.scope === "body");
  return body !== undefined && fieldsIn(body.named).some((f) => f.name === "REF" && /\\[rnw]\b/u.test(f.instr) && Number(COUNT.exec(f.shows)?.[1] ?? 0) >= from);
}

/** Whether the items are a text's numbered paragraphs: most open their part with no word before them, and state or run long. */
function areTheText(r: WordRead, blocks: readonly (readonly Item[])[]): boolean {
  const opens = blocks.filter(([first]) => first !== undefined && r.paras.slice(0, first.p.index).findLast((p) => p.said !== "") === first.under);
  const all = blocks.flat();
  const states = all.filter((i) => STATES.test(i.p.said)).length * 3 >= all.length;
  return opens.length * 2 > blocks.length && (states || all.reduce((n, i) => n + wordsOf(i.p), 0) >= PARAGRAPH * all.length);
}

const EDITED = ["rsidR", "rsidRPr", "rsidRDefault", "rsidP"];
/** Whether Word itself wrote what is inside token `at` or a paragraph there, where the one who typed it saw the numbers. */
function typedInWord(r: WordRead, at: number | null): boolean {
  const n = r.view.wdoc.stories.find((s) => s.scope === "body")?.named;
  if (n === undefined) return false;
  const from = at ?? n.t.root;
  for (let i = from; i <= (n.t.pair[from] ?? from); i++)
    if (n.t.kind[i] === TOKEN.start && (n.name[i] === "w:p" || n.name[i] === "w:r") && EDITED.some((a) => attr(n, i, "w", a) !== undefined)) return true;
  return false;
}

export interface Counting {
  readonly starts: readonly CountedOn[];
  /** Whether the file numbers its lists through on purpose, or its author saw that they do. */
  readonly meant: boolean;
}

/** Whether an item stands in the file under that number, as in a list that a heading was put into since. */
export function stoodCounted(doc: OpenDocument, { item, number }: CountedOn): boolean {
  return itemsOf(wordRead(doc)).some((i) => i.number === number && i.p.said === item);
}

/** Each heading under which a list goes on from the one before it. `alone`: whether there is no old file to go by. */
export function countedOn(doc: OpenDocument, alone: boolean): Counting {
  const r = wordRead(doc);
  const items = itemsOf(r);
  const blocks = [...Map.groupBy(items, (i) => i.under).values()];
  const on = blocks.flatMap((b, k): Item[] => {
    const [first, before] = [b[0], blocks[k - 1]?.at(-1)];
    return first === undefined || before === undefined || first.number !== before.number + 1 || GOES_ON.test(first.under?.said ?? "") ? [] : [first];
  });
  const [first] = on;
  // Lines numbered one under each heading are its parts' own names.
  if (first === undefined || blocks.filter((b) => b.length > 1).length * 2 <= blocks.length) return { starts: [], meant: false };
  const from = items.filter((i) => i.number >= first.number);
  const asks = from.filter((i) => /[?？]["”»]?$/u.test(i.p.said)).length * 2 >= from.length;
  return {
    starts: on.map((i) => ({ heading: i.under?.said ?? "", number: i.number, item: i.p.said })),
    meant: asks || called(r, items, first.number) || areTheText(r, blocks) || (alone ? typedInWord(r, null) : on.some((i) => typedInWord(r, i.p.para.at))),
  };
}
