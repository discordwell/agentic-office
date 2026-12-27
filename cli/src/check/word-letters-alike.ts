// One of the letters of a file made for a list of people that has another's name or another's sum in it: "Dear Tove Berg"
// under Marta Lind's address, £785 to pay under a table that comes to £875. Told by the other letters, of which each
// greets whom it is addressed to, and names no amount that its own table has not.
import type { OpenDocument } from "@agentic-office/contracts";
import { breaks, cut, wordRead, type Finding, type WordRead } from "@agentic-office/service/ao/check";
import { fresh, type WordLook } from "./parts.ts";
import { lettersIn, NAMES } from "./word-letters.ts";

/** So many letters at least: of three, two may be alike by chance. */
const LETTERS = 4;
const CENT = 0.005;
const AMOUNT = /[£$€] ?\d[\d,]*(?:\.\d+)?/gu;

interface Sent {
  /** What stands over the greeting on its page, as a rule whom it is to. */
  readonly over: readonly string[];
  readonly greeting: string;
  /** Its lines, and what stands in its tables. */
  readonly lines: readonly string[];
  readonly cells: readonly string[];
}

function lettersOf(read: WordRead): Sent[] {
  const lines = read.paras.filter((p) => p.said !== "");
  const letters = lettersIn(lines);
  return letters.map(({ from, to }, i) => {
    const last = letters[i - 1]?.to ?? -1;
    const between = read.paras.slice(last < 0 ? 0 : (lines[last]?.index ?? 0), (lines[from]?.index ?? 0) + 1);
    const page = between.findLast((p) => breaks(p.para))?.index ?? (last < 0 ? 0 : Number.POSITIVE_INFINITY);
    const own = lines.slice(from + 1, to);
    return {
      over: lines.slice(last + 1, from).filter((p) => p.index >= page).map((p) => p.said),
      greeting: lines[from]?.said ?? "",
      ...{ lines: own.filter((p) => !p.cell).map((p) => p.said), cells: own.filter((p) => p.cell).map((p) => p.said) },
    };
  });
}

/** The one letter that `holds` is false of while it is true of each of the others; none where it can not be told of one of them. */
function oddOne(letters: readonly Sent[], holds: (l: Sent) => boolean | null): Sent | null {
  const told = letters.map(holds);
  const odd = told.flatMap((t, i) => (t === false ? [i] : []));
  return told.includes(null) || odd.length !== 1 ? null : (letters[odd[0] ?? 0] ?? null);
}
const namesIn = (text: string): string[] => (text.match(NAMES) ?? []).filter((n) => !/^(?:dear|hello|mrs|miss|prof|doctor|professor)$/iu.test(n));

function otherName(letters: readonly Sent[]): Finding[] {
  const over = letters.map((l) => new Set(namesIn(l.over.join(" "))));
  const odd = oddOne(letters, (l) => {
    const greeted = namesIn(l.greeting);
    const own = over[letters.indexOf(l)] ?? new Set();
    return greeted.length === 0 || own.size === 0 ? null : greeted.some((n) => own.has(n));
  });
  if (odd === null) return [];
  // The name of another who gets a letter, and no short form of the own one.
  const [other] = letters.filter((l, i) => l !== odd && namesIn(odd.greeting).every((n) => over[i]?.has(n)));
  const [first] = odd.over;
  if (other === undefined || first === undefined) return [];
  const at = `the letter under "${cut(first)}"`;
  return [{ key: `letter greets ${odd.greeting}`, at, seen: `it begins "${cut(odd.greeting)}", who has a letter of their own, while each of the other ${letters.length - 1} greets whom it is addressed to`, fix: "Greet whom it is to", rank: 1 }];
}

/** The amounts of some lines, by what they come to: "£515" and "£515.00" are one. */
const amountsIn = (lines: readonly string[]): Map<number, string> =>
  new Map(lines.flatMap((t) => t.match(AMOUNT) ?? []).map((a) => [Number(a.replaceAll(/[^\d.]/gu, "")), a]));

function otherSum(letters: readonly Sent[]): Finding[] {
  const said = letters.map((l) => amountsIn(l.lines));
  const every = (n: number): boolean => said.every((s) => s.has(n));
  const stray = (l: Sent): string[] | null => {
    const held = amountsIn(l.cells);
    const own = [...(said[letters.indexOf(l)] ?? [])].filter(([n]) => !every(n));
    const off = own.filter(([n]) => !held.has(n));
    // "We have your £100 already, so please pay £225" of a table that comes to £325.
    const [paid, left, ...more] = off.map(([n]) => n);
    const isShared = paid !== undefined && left !== undefined && more.length === 0 && [...held.keys()].some((n) => Math.abs(n - paid - left) < CENT);
    return held.size === 0 || own.length === 0 ? null : isShared ? [] : off.map(([, a]) => a);
  };
  const odd = oddOne(letters, (l) => stray(l)?.length === 0);
  const [amount] = odd === null ? [] : (stray(odd) ?? []);
  if (odd === null || amount === undefined) return [];
  const line = odd.lines.find((t) => t.includes(amount)) ?? "";
  return [{ key: `letter sum ${odd.greeting} ${amount}`, at: `the letter that begins "${cut(odd.greeting)}"`, seen: `${amount} in "${cut(line)}" stands nowhere in its table, as the amounts of each of the other ${letters.length - 1} letters do in theirs`, fix: "Put right the one that is wrong", rank: 1 }];
}

function unlike(doc: OpenDocument): Finding[] {
  const letters = lettersOf(wordRead(doc));
  return letters.length < LETTERS ? [] : [...otherName(letters), ...otherSum(letters)];
}
export const lettersUnlike = (at: WordLook): Finding[] => fresh(at, unlike);
