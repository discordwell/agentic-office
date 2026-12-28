// The sections of deck.md's slide list, which is laid out from the slides' own files. A section's line there given
// another name is read as that name on the head line of each slide still under the old one, as if typed there, so the
// save renames the section. A changed section line that is not how the slides' heads have it is named as not written.
import { lineTail, oneLine, plainOf } from "@agentic-office/service/ao/deck";

const LINE = /^## section "(.*)"\s*$/u;

interface Listed {
  readonly name: string;
  /** Its place among deck.md's lines, from 0. */
  readonly at: number;
}
const listed = (text: string): Listed[] =>
  text.split("\n").flatMap((l, at) => {
    const m = LINE.exec(l);
    return m === null ? [] : [{ name: plainOf(lineTail(m[1] ?? "")), at }];
  });

export const isSection = (line: string): boolean => LINE.test(line);

/** A slide file's text with the section its head line names, if it names one, given the name `to` finds for it. */
export function sectionNamed(text: string, to: (name: string) => string | undefined): string {
  const [head = "", ...rest] = text.split("\n");
  const renamed = head.replace(/(· section ")([^"]*)"/u, (whole, before: string, name: string) => {
    const now = to(plainOf(lineTail(name)));
    return now === undefined ? whole : `${before}${oneLine(now)}"`;
  });
  return [renamed, ...rest].join("\n");
}

/** The folder's files with each section deck.md's list names anew under that name on its slides' head lines. */
export function sectionsListed(base: string, files: ReadonlyMap<string, string>): ReadonlyMap<string, string> {
  const [was, is] = [listed(base).map((x) => x.name), listed(files.get("deck.md") ?? "").map((x) => x.name)];
  if (was.length !== is.length || new Set(was).size !== was.length) return files;
  const anew = new Map(
    was.flatMap((from, i) => {
      const to = is[i] ?? "";
      return to === "" || was.includes(to) ? [] : [[from, to] as const];
    }),
  );
  if (anew.size === 0) return files;
  return new Map(
    [...files].map(([file, text]) => [file, file.startsWith("slides/") ? sectionNamed(text, (n) => anew.get(n)) : text]),
  );
}

/** deck.md's section lines, by their place from 0, that a save changed and that are not the sections the heads ask. */
export function sectionsAstray(base: string, now: string, heads: readonly (string | null)[]): ReadonlySet<number> {
  const [was, is] = [listed(base), listed(now)];
  const asked = heads.filter((h, i) => h !== null && h !== heads.slice(0, i).findLast((x) => x !== null));
  if (is.map((x) => x.name).join("\u0000") === asked.join("\u0000")) return new Set();
  const had = new Set(was.map((x) => x.name));
  const stood = (x: Listed, i: number): boolean => (was.length === is.length ? was[i]?.name === x.name : had.has(x.name));
  return new Set(is.filter((x, i) => !stood(x, i)).map((x) => x.at));
}
