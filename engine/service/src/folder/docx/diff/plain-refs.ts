// Clause numbers typed as words among a line's new ones, "clause 9.3", in a document whose own references are live:
// each is made a live one like them (new-refs.ts) where it names one clause without doubt. No doubt is: the word before
// it is one the document's own references follow, no other document is named after it, it is no label of the line's own,
// and the clause that has the number once the save is written is one that had it before, or none had (SetRef.was).
import type { ProjectedBlock } from "@agentic-office/contracts";
import type { FolderBase } from "@agentic-office/contracts/folder";
import { refShown, remembering, TOKENS, tokensIn } from "@agentic-office/contracts/marks";
import type { Steps } from "@agentic-office/contracts/turns";
import type { AnchorId } from "@agentic-office/types";
import { keptWith } from "../../../core/kept.ts";
import { wordDiff } from "../../../core/ops/diff.ts";
import { blocksIn } from "./base.ts";
import { anotherBefore, ELSEWHERE, ITEMS, JOINED, NO_UNIT, NUMBER, OF_ANOTHER, PARTS, typedNumber } from "./pointer-words.ts";

/** An item under its number, "3.1(b)", and none under that. */
const ITEM = "(?:\\((?:\\p{L}{1,4}|\\d{1,2})\\))?(?!\\()";
const FULL = `${NUMBER}${ITEM}`;
const PHRASE = new RegExp(
  `(?<!\\p{L})(?<word>${PARTS}|${ITEMS})[ \\u00a0](?<numbers>${FULL}(?:(?:${JOINED})${FULL})*)${NO_UNIT}`,
  "dgiu",
);
const WORD = new RegExp(`^(?:${PARTS}|${ITEMS})$`, "iu");
/** A live reference and the word it follows, on its own or as one of several: "clauses ⟦3⟧ and ⟦4⟧". */
const LIVE = new RegExp(`(?<!\\p{L})(?<word>${PARTS}|${ITEMS})[ \\u00a0]⟦field REF[^⟦⟧]*⟧`, "giu");

interface PlainRef {
  readonly word: string;
  /** Where the word starts, and the number. */
  readonly from: number;
  readonly at: number;
  readonly number: string;
}

/** Whether the word has a plural of its own, so it names one number: in "clause 3 and 4 boats" the 4 is none. */
const single = (word: string): boolean => ["s", "n", "en", "e", "es"].some((end) => WORD.test(`${word}${end}`));

const phrasesIn: (text: string) => readonly PlainRef[] = remembering((text) => phrasesAnew(text));

function phrasesAnew(text: string): PlainRef[] {
  const plain = text.replace(TOKENS, (t) => "\uFFFC".repeat(t.length));
  return [...plain.matchAll(PHRASE)].flatMap((m): PlainRef[] => {
    const [before, after] = [plain.slice(0, m.index), plain.slice(m.index + m[0].length)];
    if (ELSEWHERE.test(after) || OF_ANOTHER.test(after) || anotherBefore(before, m[0]) !== null) return [];
    const word = m.groups?.["word"] ?? "";
    const numbers = m.groups?.["numbers"] ?? "";
    const start = m.indices?.groups?.["numbers"]?.[0] ?? m.index;
    const all = [...numbers.matchAll(new RegExp(FULL, "gu"))].map((n) => ({
      word,
      from: m.index,
      at: start + n.index,
      number: n[0],
    }));
    return single(word) ? all.slice(0, 1) : all;
  });
}

/** Whether two words are one but for its ending: "clause" and "clauses". */
function sameWord(a: string, b: string): boolean {
  const [short, long] = [a.toLowerCase(), b.toLowerCase()].sort((x, y) => x.length - y.length) as [string, string];
  return long.startsWith(short) && long.length - short.length <= 2;
}

/** A paragraph's number as its reader sees it: the one Word counts, or one typed before its words. */
function numberOf(b: ProjectedBlock): string | null {
  if (!("text" in b)) return null;
  const label = "list" in b ? (b.list?.label ?? null) : null;
  return label === null ? typedNumber(b.text) : (/(\d+(?:\.\d+)*)[.)]?\s*$/u.exec(label)?.[1] ?? null);
}
const itemOf = (b: ProjectedBlock): string | null => {
  const label = "list" in b ? (b.list?.label ?? null) : null;
  return label === null ? null : (/^\(?(\p{L}{1,4})[.)]*$/u.exec(label.trim())?.[1] ?? null);
};

/** A paragraph with a number of its own, or an item's letter. */
interface Named {
  readonly number: string | null;
  readonly item: string | null;
  readonly anchor: AnchorId;
}

/** By number, the paragraphs that have it, and those of the items under each as "3.1(b)". */
function numbered(all: readonly Named[]): Map<string, AnchorId[]> {
  const out = new Map<string, AnchorId[]>();
  let last: string | null = null;
  for (const { number, item, anchor } of all) {
    if (number !== null) last = number;
    const name = number ?? (item === null || last === null ? null : `${last}(${item})`);
    if (name === null) continue;
    const had = out.get(name);
    if (had === undefined) out.set(name, [anchor]);
    else had.push(anchor);
  }
  return out;
}

export interface PlainFacts {
  /** The words the document's own references follow. */
  readonly words: readonly string[];
  readonly had: ReadonlyMap<string, readonly AnchorId[]>;
}

/** The words that a text's own references follow, and those of its references that show a number. */
const liveIn = remembering((text) => ({
  words: [...text.matchAll(LIVE)].map((m) => m.groups?.["word"] ?? ""),
  numbers: tokensIn(text).filter((x) => /\d/u.test(refShown(x) ?? "")),
}));

/** What blocks of the body say of references: the words live ones follow, how many live ones show a number, and how often each word a number typed after it. */
interface Said {
  readonly words: readonly string[];
  readonly live: number;
  readonly plain: ReadonlyMap<string, number>;
  readonly named: readonly Named[];
}
const saidBy = keptWith<Said>();

function saidIn(blocks: readonly ProjectedBlock[]): Said {
  const body = blocks.filter((b) => b.scope === "body");
  const texts = body.flatMap((b) => ("text" in b ? [b.text] : []));
  const read = texts.map(liveIn);
  const plain = new Map<string, number>();
  for (const { word } of texts.flatMap(phrasesIn)) plain.set(word, (plain.get(word) ?? 0) + 1);
  const named = body.flatMap((b): Named[] => {
    const number = numberOf(b);
    const item = number === null ? itemOf(b) : null;
    return number === null && item === null ? [] : [{ number, item, anchor: b.anchor }];
  });
  return { words: [...new Set(read.flatMap((r) => r.words))], live: read.reduce((n, r) => n + r.numbers.length, 0), plain, named };
}

/** What the document says of its references; null: they are plain words, in the main, and new ones stay so. */
export function* plainFacts(base: FolderBase): Steps<PlainFacts | null> {
  const all: Said[] = [];
  for (const blocks of blocksIn(base)) {
    all.push(saidBy(blocks, [], () => saidIn(blocks)));
    yield;
  }
  const words = [...new Set(all.flatMap((s) => s.words))];
  const live = all.reduce((n, s) => n + s.live, 0);
  const plain = new Map<string, number>();
  for (const [word, n] of all.flatMap((s) => [...s.plain])) plain.set(word, (plain.get(word) ?? 0) + n);
  const typed = [...plain].reduce((n, [word, k]) => (words.some((w) => sameWord(w, word)) ? n + k : n), 0);
  if (words.length === 0 || live <= typed) return null;
  return { words: [...new Set(words.map((w) => w.toLowerCase()))], had: numbered(all.flatMap((s) => s.named)) };
}

export interface Meant {
  readonly at: number;
  readonly shown: string;
  readonly was: readonly AnchorId[];
}

/** Whether the phrase labels its own line, as "Clause 5" and "Clause 5: Fees" do, and not "Clause 5 applies". */
const labels = (text: string, p: PlainRef): boolean =>
  text.slice(0, p.from).trim() === "" && !/^,? \p{Ll}/u.test(text.slice(p.at + p.number.length));

/** The numbers of `text` that are meant as references: `had`, the text it takes the place of, has none of their words. */
export function meantIn(facts: PlainFacts, text: string, had: string): Meant[] {
  const found = phrasesIn(text).filter((p) => facts.words.some((w) => sameWord(w, p.word)) && !labels(text, p));
  if (found.length === 0) return [];
  const { kept } = wordDiff(had, 0, text, false);
  const stood = (from: number, to: number): boolean =>
    kept.some((k) => k.given < to && k.given + k.givenText.length > from && k.givenText.trim() !== "");
  return found.flatMap((p) =>
    stood(p.from, p.from + p.word.length) || stood(p.at, p.at + p.number.length)
      ? []
      : [{ at: p.at, shown: p.number, was: facts.had.get(p.number) ?? [] }],
  );
}
