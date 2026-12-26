// The answers to a test, or a key to its choices, that are more or fewer than its questions since a save put one in or
// took one out: "Answers" with five numbers under four questions, or a table "Question | 1 | 2 | 3 | 4". Certain where
// both were as many before.
import type { Place } from "./places.ts";
import { typedNumber } from "../../folder/docx/diff/pointer-words.ts";

const ANSWERS = /^(?:\p{L}+ )?(?:answers?|answer key|key|solutions?|mark(?:ing)? scheme|lösungen|corrigés?|soluciones|soluzioni|respostas|antwoorden|fasit|facit)(?: \p{L}+)?\s*:?$/iu;
/** Questions from which on a key goes with them. */
const FEW = 3;

export interface Unkeyed {
  readonly place: Place;
  readonly questions: number;
  readonly answers: number;
}

const numberAt = (p: Place): number => Number(p.mark ?? typedNumber(p.text) ?? /^(\d{1,3})(?=[\s:–—-])/u.exec(p.text)?.[1] ?? Number.NaN);
/** How far places count one by one from 1, each number once; 0 where they do not. */
function countOf(places: readonly Place[]): number {
  const numbers = places.filter((p) => p.cells === undefined && p.kind !== "running" && p.kind !== "unseen" && p.kind !== "aside").map(numberAt).filter(Number.isInteger);
  return numbers.every((n, k) => n === k + 1) ? numbers.length : 0;
}
/** How many a table's row, "Question | 1 | 2 | 3", or its first column counts. */
function countedBy(rows: readonly Place[]): number {
  const [head = [], ...body] = rows.map((r) => (r.cells ?? []).map((c) => c.trim()));
  const inTurn = (cells: readonly string[]): number => (cells.length >= FEW - 1 && cells.every((c, k) => Number(c.replace(/[.)]$/u, "")) === k + 1) ? cells.length : 0);
  return Math.max(inTurn(head.slice(1)), inTurn(body.map((r) => r[0] ?? "")), inTurn([head, ...body].map((r) => r[0] ?? "")));
}

function keyIn(places: readonly Place[]): Unkeyed | null {
  const heads = places.flatMap((p, k) => (p.cells === undefined && p.kind !== "running" && p.kind !== "unseen" && ANSWERS.test(p.text.trim()) ? [k] : []));
  const [at] = heads;
  const place = places[at ?? -1];
  if (at === undefined || place === undefined || heads.length > 1) return null;
  const under = places.slice(at + 1);
  const next = under.findIndex((p) => p.kind === "head");
  const own = next < 0 ? under : under.slice(0, next);
  const rows = own.filter((p) => p.cells !== undefined && p.table === own.find((q) => q.cells !== undefined)?.table);
  const answers = countOf(own) || countedBy(rows);
  return { place, questions: countOf(places.slice(0, at)), answers };
}

export function unkeyedIn(before: readonly Place[], after: readonly Place[]): Unkeyed | null {
  const was = keyIn(before);
  if (was === null || was.questions < FEW || was.questions !== was.answers) return null;
  const now = keyIn(after);
  return now === null || now.questions < 2 || now.answers < 2 || now.questions === now.answers ? null : now;
}
