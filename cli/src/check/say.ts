// The words of ao check: each finding with its place, what a person sees and what to write, the worst first.
import type { Finding } from "@agentic-office/service/ao/check";
import type { StillFault } from "../still-faults.ts";

const upper = (t: string): string => t.charAt(0).toUpperCase() + t.slice(1);
const rankOf = (n: number): Finding["rank"] => (n <= 1 ? 1 : n === 2 ? 2 : 3);

/** A file that its program, or ao, cannot read. */
export const unopened = (program: string, why: string): Finding => ({
  key: "does not open",
  at: "the file",
  seen: `it does not open as it should in ${program}: ${why}`,
  fix: "Write it again from the file as it was",
  rank: 1,
});

/** A place in a file of the folder, which a file changed by a script may not have. */
const IN_FOLDER = /^In (?:book|format|charts|names|deck|body|styles|sheets\/\S+|slides\/\S+|body\/\S+)(?:\.md)? (?:lines? [\d, and]+ )?/u;

/** A fault a save names, in words for a file whatever wrote it: without the folder's file and line. */
export function outsideFolder(f: StillFault): Finding {
  const fix = f.fix
    .replace(IN_FOLDER, "")
    .replace(/: set (\S+) ([\d.]+) on format\.md's widths line/u, ": set that width on $1")
    .replace(/,? (?:in|on its line in) (?:format|charts|book)\.md$/u, "");
  return { key: f.key, at: f.at, seen: f.seen, fix: upper(fix), rank: rankOf(f.rank) };
}

/** Findings said one by one; past this many the rest are counted. */
const SAID = 12;
/** Places a line of like findings names. */
const PLACES = 6;

/** What makes findings alike: what is seen and what to do, whatever the words and sizes. */
const alike = (f: Finding): string => `${f.rank} ${f.seen} ${f.fix}`.replace(/"[^"]*"/gu, "").replace(/[\d.]+/gu, "");
/** Where a finding stands, less the piece it is on: `slide 3`. */
const placeOf = (f: Finding): string => /^(?:slide|page) \d+/u.exec(f.at)?.[0] ?? f.at;

/** One line for findings that are alike: the first in full, and where the others stand. */
function lineOf(fs: readonly Finding[]): string {
  const [f, ...rest] = fs;
  if (f === undefined) return "";
  const line = `- ${f.at}: ${f.seen}. ${f.fix}.`;
  const places = [...new Set(rest.map(placeOf))];
  const more = places.length - PLACES;
  return rest.length === 0 ? line : `${line} ${rest.length} more like it: ${places.slice(0, PLACES).join(", ")}${more > 0 ? ` and ${more} more` : ""}.`;
}

/** A line a finding, the worst first, those alike in one. */
export function findingLines(all: readonly Finding[]): string[] {
  const lines = [...Map.groupBy(all.toSorted((a, b) => a.rank - b.rank), alike).values()].map(lineOf);
  const more = lines.length - SAID;
  return [...lines.slice(0, SAID), ...(more > 0 ? [`- and ${more} more, less in the way`] : [])];
}
