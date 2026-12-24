// The year, month or quarter a file was of before, which its title, subject, keywords or comments still say: made from
// last year's, its pages read "Harvest supper 2027", and "File, Info", a browser's tab and a PDF made from it "Harvest
// supper 2026". Said only where a line that gave those words stands with another year or month in their place, no two of
// them with different ones, and no line gives the old words still.
import type { OpenDocument } from "@agentic-office/contracts";
import { fileProperties } from "../../core/index.ts";
import { DAY_NAMES } from "../stale/dates.ts";
import { HELD, mendsOf, nameOf, type Kind } from "./properties-renamed.ts";
import { cut, listed, type Finding } from "./things.ts";

const YEAR = /(?<!\p{N})(?:19|20)\d\d(?!\p{N})/u;
/** Words of a property looked for in the text: past these it is a sentence. */
const WORDS = 16;

const partsOf = (text: string): string[] => text.match(/\p{L}+|\p{N}+|[^\p{L}\p{N}]+/gu) ?? [];
const maskOf = (part: string): string => (/^\p{N}+$/u.test(part) ? "0" : DAY_NAMES.has(part.toLowerCase()) ? "M" : part);
const shapeOf = (text: string): string => partsOf(text).map(maskOf).join("");

/** The longest run of a property's words with a year in it that the old text has: "Harvest supper 2026" of "Plan: Harvest supper 2026". */
function phraseIn(value: string, was: readonly string[]): string | null {
  const words = [...value.matchAll(/\S+/gu)].map((m) => ({ from: m.index, to: m.index + m[0].length }));
  if (!YEAR.test(value) || words.length > WORDS) return null;
  const runs = words.flatMap(({ from }, i) => words.slice(i).map(({ to }) => value.slice(from, to).replace(/^[^\p{L}\p{N}]+|[^\p{L}\p{N}]+$/gu, "")));
  return runs.filter((r) => YEAR.test(r)).toSorted((a, b) => b.length - a.length).find((r) => was.some((l) => l.includes(r))) ?? null;
}

/** What stands in `now` where `line` had `phrase` as words of its own, the two lines differing in days, months and numbers alone. */
function inPlace(line: string, phrase: string, now: string): string[] {
  const first = partsOf(line.slice(0, line.indexOf(phrase))).length;
  const at = (text: string): string => partsOf(text).slice(first, first + partsOf(phrase).length).join("");
  return at(line) === phrase ? [at(now)] : [];
}

/** `was` and `now`: the paragraphs or cells of each file, and those of its headers and footers. */
export function datedBehind(doc: OpenDocument, was: readonly string[], now: readonly string[], kind: Kind): Finding[] {
  const properties = fileProperties(doc);
  const says = HELD.flatMap((p) => {
    const value = properties[p] ?? "";
    const phrase = phraseIn(value, was);
    return phrase === null || now.some((l) => l.includes(phrase)) ? [] : [{ p, value, phrase }];
  });
  if (says.length === 0) return [];
  const known = new Set(was);
  const fresh = Map.groupBy(new Set(now.filter((l) => !known.has(l))), shapeOf);
  return [...Map.groupBy(says, (s) => s.phrase)].flatMap(([phrase, held]): Finding[] => {
    const puts = new Set(was.filter((l) => l.includes(phrase)).flatMap((l) => (fresh.get(shapeOf(l)) ?? []).flatMap((n) => inPlace(l, phrase, n))));
    const [put, ...more] = puts;
    if (put === undefined || put === phrase || more.length > 0 || held.some((h) => h.value.includes(put))) return [];
    const names = held.map(({ p }) => nameOf(p));
    return [
      {
        key: `properties dated ${phrase}`,
        at: "the file",
        seen: `its ${listed(names)} (File, Info) still ${names.length === 1 && !names[0]?.endsWith("s") ? "says" : "say"} "${cut(phrase, 60)}", where its text now says "${cut(put, 60)}"`,
        fix: `Write that there too (${mendsOf(kind, held.map(({ p, value }) => [p, value.replaceAll(phrase, put)] as const))})`,
        rank: 2,
      },
    ];
  });
}
