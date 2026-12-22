// The words of ao check: each finding with its place, what a person sees and what to write, the worst first.
import type { Untrue } from "@agentic-office/service/ao";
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

export const fromUntrue = (u: Untrue): Finding => ({ key: `untrue ${u.key}`, at: u.at, seen: u.seen, fix: u.fix, rank: u.rank });

/** Findings said one by one; past this many the rest are counted. */
const SAID = 12;

export function findingLines(all: readonly Finding[]): string[] {
  const sorted = all.toSorted((a, b) => a.rank - b.rank);
  const more = sorted.length - SAID;
  return [
    ...sorted.slice(0, SAID).map((f) => `- ${f.at}: ${f.seen}. ${f.fix}.`),
    ...(more > 0 ? [`- and ${more} more, less in the way`] : []),
  ];
}
