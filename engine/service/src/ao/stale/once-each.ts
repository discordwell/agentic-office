// Names of which each stood once in every round of a table and one stands twice since a save: a team in two matches of
// one day, a person on two duties at once, a guest at two tables. Certain, since the same names stood in the other rounds
// too and in none of them twice.
import type { ColumnOff } from "./kept-columns.ts";
import type { Place } from "./places.ts";
import { cellOf, type Table } from "./table-columns.ts";

const NAME = /^\p{Lu}[\p{L}.'’&-]*(?: [\p{L}\d.'’&-]+){0,3}$/u;
/** Words that many a cell holds and that name nobody. */
const NOBODY = /^(?:none|nobody|no one|all|both|any|off|free|closed|open|tb[acd]|n\/?a|yes|no|to be \p{L}+|everyone|bye|rest|break|lunch|spare|vacant|empty|done|am|pm)$/iu;
/** Rounds, and names of a list, from which on it is no chance that none stands twice. */
const [ROUNDS, GUESTS] = [3, 6];

/** What a round is called, or a cell that names one: a day, "Round 3", "Week 2". */
const ROUND = /(?<!\p{L})(?:rounds?|days?|dates?|weeks?|sessions?|slots?|times?|shifts?|match ?days?|heats?|periods?|tag|datum|woche|runde|schicht|jour|semaine|tour|fecha|día|semana|turno)(?!\p{L})/iu;
const DAY = /^(?:(?:mon|tues?|wed(?:nes)?|thu(?:rs)?|fri|sat(?:ur)?|sun)(?:day)?|\d{4}-\d\d-\d\d.*|\d{1,2}[/. ](?:\d{1,2}|\p{L}{3,9})[/. ]?(?:\d{2,4})?)$/iu;

const namesIn = (cell: string): string[] => cell.split(/\s*(?:,|;|\n| and | & )\s*/u).map((n) => n.trim()).filter((n) => n !== "" && !NOBODY.test(n));
const isNames = (t: Table, k: number): boolean => t.body.every((p) => p.formulas?.has(k) !== true && namesIn(cellOf(p, k)).every((n) => NAME.test(n))) && t.body.some((p) => namesIn(cellOf(p, k)).length > 0);

/** A column of names turned round, "Alder, Ines" in each cell: one person each, and two of a family share the first word. */
function areTurned(t: Table, k: number): boolean {
  const cells = t.body.map((p) => cellOf(p, k)).filter((c) => c !== "");
  return cells.length > 0 && cells.every((c) => /^[^,;\n&]+, [^,;\n&]+$/u.test(c));
}

interface Stand {
  readonly place: Place;
  readonly column: number;
  readonly name: string;
}
/** Who stands in each round: `by` names the round of a row. */
function rounds(t: Table, columns: readonly number[], by: (p: Place) => string): Map<string, Stand[]> {
  return Map.groupBy(t.body.flatMap((place) => columns.flatMap((column) => namesIn(cellOf(place, column)).map((name) => ({ place, column, name })))), (s) => by(s.place));
}
const twiceIn = (round: readonly Stand[]): string | undefined => [...Map.groupBy(round, (s) => s.name)].find(([, all]) => all.length > 1)?.[0];

function doubled(was: Table, now: Table, columns: readonly number[], by: (p: Place) => string, called: (p: Place) => string): ColumnOff[] {
  const [olds, news] = [rounds(was, columns, by), rounds(now, columns, by)];
  if (olds.size < ROUNDS || [...olds.values()].some((r) => twiceIn(r) !== undefined)) return [];
  // Names that come back in other rounds could have stood twice in one.
  const everyone = [...olds.values()].flatMap((r) => r.map((s) => s.name));
  if (new Set(everyone).size * 2 > everyone.length) return [];
  const had = new Map(was.body.map((p) => [p.id, p.text]));
  return [...news.values()].flatMap((round): ColumnOff[] => {
    const name = twiceIn(round);
    const stands = round.filter((s) => s.name === name);
    const own = stands.findLast((s) => had.get(s.place.id) !== s.place.text);
    if (name === undefined || own === undefined) return [];
    const [some, here] = [new Set(everyone), new Set(round.map((s) => s.name))];
    const isFull = [...olds.values()].every((r) => new Set(r.map((s) => s.name)).size === some.size);
    const missing = isFull ? [...some].filter((n) => !here.has(n)) : [];
    return [{ kind: "once", place: own.place, column: own.column, shows: name, seen: `"${name}" stands ${stands.length === 2 ? "twice" : `${stands.length} times`} ${called(own.place)} now, where nobody stood twice in any${missing.length === 1 ? `, and "${missing[0] ?? ""}" not at all` : ""}` }];
  }).slice(0, 1);
}

/** Lists of names in a column of which no two rows had one: guests at their tables. */
function seatedTwice(was: Table, now: Table, k: number): ColumnOff[] {
  const all = (t: Table): Stand[] => t.body.flatMap((place) => namesIn(cellOf(place, k)).map((name) => ({ place, column: k, name })));
  const olds = all(was);
  // One row that names many, among others for all, is no table of guests.
  if (olds.length < GUESTS || olds.length < was.body.length * 2 || new Set(olds.map((s) => s.place)).size < 2 || twiceIn(olds) !== undefined) return [];
  const news = all(now);
  const name = twiceIn(news);
  const stands = news.filter((s) => s.name === name);
  const had = new Map(was.body.map((p) => [p.id, p.text]));
  const own = stands.findLast((s) => had.get(s.place.id) !== s.place.text);
  const other = stands.find((s) => s !== own);
  if (name === undefined || own === undefined || other === undefined) return [];
  const where = other.place === own.place ? "twice in this row" : `here and in the row "${cellOf(other.place, k === 0 ? 1 : 0)}"`;
  return [{ kind: "once", place: own.place, column: k, shows: name, seen: `"${name}" stands ${where} now, where each name stood once` }];
}

export function onceUnkept(was: Table, now: Table): ColumnOff[] {
  const names = was.heads.flatMap((_, k) => (isNames(was, k) && isNames(now, k) && !areTurned(was, k) ? [k] : []));
  for (const k of names) {
    const seated = seatedTwice(was, now, k);
    if (seated.length > 0) return seated;
  }
  // Columns that have people in common; "Mon" beside them names the round, as a number does.
  const of = new Map(names.map((k) => [k, new Set(was.body.flatMap((p) => namesIn(cellOf(p, k))))]));
  const people = names.filter((k) => names.some((j) => j !== k && of.get(k)?.isDisjointFrom(of.get(j) ?? new Set()) === false));
  if (people.length < 2) return [];
  const first = was.heads.findIndex((_, k) => !people.includes(k));
  const label = first < 0 ? "" : (now.heads[first] ?? "");
  // The rows of a survey, each with an ID, hold the same choices in several columns.
  const isRound = ROUND.test(label) || was.body.every((p) => DAY.test(cellOf(p, first)) || ROUND.test(cellOf(p, first)));
  return first < 0 || !isRound ? [] : doubled(was, now, people, (p) => cellOf(p, first), (p) => `${label === "" ? "in" : `at "${label}"`} ${cellOf(p, first) === "" ? "this row" : cellOf(p, first)}`);
}
