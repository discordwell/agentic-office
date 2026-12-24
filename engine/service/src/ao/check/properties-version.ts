// The version a file gave itself before, which its title, subject, keywords or comments still say: the header reads
// "Revision P4" since a change, and "File, Info" and a browser's tab "Design calculation P2". Said only where a line that
// gave the old version stands with another in its place, no two of them with different ones, and none beside them that
// still gives the old one: a form that a manual names by its own version may be a new one while the manual is not.
import type { OpenDocument } from "@agentic-office/contracts";
import { fileProperties } from "../../core/index.ts";
import { DAY_NAMES } from "../stale/dates.ts";
import { NAMES } from "../stale/version.ts";
import { HELD, mendsOf, nameOf, type Kind } from "./properties-renamed.ts";
import { cut, listed, type Finding } from "./things.ts";

const NUMBER = "\\d{1,3}(?:\\.\\d{1,3}){0,3}|\\p{Lu}\\d{0,2}";
const END = "(?![\\p{L}\\p{N}]|[.,]\\p{N})";
/** "Revision P2", "version 6", "v6", "Rev. 4". */
const GIVEN = new RegExp(`(?<![\\p{L}\\p{N}])(?:${NAMES}|rev|ver|v)\\.?(?: (?:no|nr|number)\\.?)?[ ._:-]{0,2}(?<n>${NUMBER})${END}`, "dgiu");
/** "P2" alone, as drawings and calculations are stamped. */
const CODE = new RegExp(`(?<![\\p{L}\\p{N}])(?<n>[A-Z]\\d{1,2})${END}`, "dgu");

/** A version as a text gives it: its words, and its number or letter with its place among them. */
interface Given {
  readonly text: string;
  readonly n: string;
  readonly at: number;
}

const givenBy = (mark: RegExp, text: string): Given[] =>
  [...text.matchAll(mark)].flatMap((m) => {
    const [n, at] = [m.groups?.["n"] ?? "", m.indices?.groups?.["n"]?.[0] ?? 0];
    // "Issue of" and "version a" give none.
    return n === n.toUpperCase() ? [{ text: m[0], n, at }] : [];
  });

/** Words beside a version, past which a line is a sentence. */
const STAMP = 10;
/** A line that gives one version, and its other words, less the names of months: the day beside a version changes with it. */
interface Stamp {
  readonly given: Given;
  readonly rest: string;
}
function stampOf(line: string): Stamp | null {
  const [given, ...more] = givenBy(GIVEN, line);
  if (given === undefined || more.length > 0) return null;
  const rest = (`${line.slice(0, given.at)} ${line.slice(given.at + given.n.length)}`.toLowerCase().match(/\p{L}+/gu) ?? []).filter((w) => !DAY_NAMES.has(w));
  return rest.length > STAMP ? null : { given, rest: rest.join(" ") };
}
/** Whether a line says no more than the version, as an entry in the file's own record of them does. */
const isAlone = ({ rest }: Stamp): boolean => !rest.includes(" ");
const stampsIn = (lines: readonly string[]): Stamp[] => lines.flatMap((l) => stampOf(l) ?? []);

/** `was` and `now`: the paragraphs or cells of each file, and those of its headers and footers. */
export function versionBehind(doc: OpenDocument, was: readonly string[], now: readonly string[], kind: Kind): Finding[] {
  const properties = fileProperties(doc);
  const says = HELD.flatMap((p) => {
    const value = properties[p] ?? "";
    return [...givenBy(GIVEN, value), ...givenBy(CODE, value)].slice(0, 1).map((given) => ({ p, value, given }));
  });
  if (says.length === 0) return [];
  const [had, has] = [new Set(was), new Set(now)];
  const [gone, fresh, kept] = [stampsIn([...had].filter((l) => !has.has(l))), stampsIn([...has].filter((l) => !had.has(l))), stampsIn([...has].filter((l) => had.has(l)))];
  return [...Map.groupBy(says, ({ given }) => given.n)].flatMap(([n, held]): Finding[] => {
    const lines = new Set(gone.filter((s) => s.given.n === n).map((s) => s.rest));
    const puts = fresh.filter((s) => s.given.n !== n && lines.has(s.rest));
    const [put, first] = [puts[0]?.given, held[0]?.given];
    if (put === undefined || first === undefined || puts.some((s) => s.given.n !== put.n) || kept.some((s) => s.given.n === n && !isAlone(s))) return [];
    const mends = mendsOf(kind, held.map(({ p, value, given }) => [p, `${value.slice(0, given.at)}${put.n}${value.slice(given.at + n.length)}`] as const));
    const names = held.map(({ p }) => nameOf(p));
    return [
      {
        key: `properties version ${n}`,
        at: "the file",
        seen: `its ${listed(names)} (File, Info) still ${names.length === 1 && !names[0]?.endsWith("s") ? "says" : "say"} "${cut(first.text, 40)}", where its text now says "${cut(put.text, 40)}"`,
        fix: `Write ${put.n} there too (${mends})`,
        rank: 2,
      },
    ];
  });
}
