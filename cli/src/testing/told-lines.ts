// What a save's receipt gives to write whole: "write these lines over lines 4 to 8:" with the lines under it, and
// "on its line 1 write `layout "…"`"; and both done, as an agent does them.
import { readFileSync, writeFileSync } from "node:fs";
import { basename, join } from "node:path";
import { slidePath } from "./deck-folder.ts";

export interface ToldLines {
  /** The entry's own line of the receipt. */
  readonly line: string;
  readonly layout: string | null;
  readonly over: readonly [from: number, to: number] | null;
  readonly lines: readonly string[];
}

/** The receipt's entry on slide n under the header `head` matches; null for none. */
export function toldLines(file: string, receipt: string, head: RegExp, n: number): ToldLines | null {
  const all = receipt.split("\n");
  const from = all.findIndex((l) => head.test(l));
  if (from < 0) return null;
  const name = `slides/${basename(slidePath(file, n))}`;
  const until = all.findIndex((l, i) => i > from && !/^(?:- | {4})/u.test(l));
  const under = all.slice(from + 1, until < 0 ? undefined : until);
  const at = under.findIndex((l) => l.startsWith(`- ${name}: `) || l.includes(` ${name} can show `));
  const line = under[at];
  if (line === undefined) return null;
  const next = under.findIndex((l, i) => i > at && l.startsWith("- "));
  const over = /over lines? (\d+)(?: to (\d+))?:$/u.exec(line);
  return {
    line,
    layout: /on its line 1 write `layout "([^"]+)"`/iu.exec(line)?.[1] ?? null,
    over: over === null ? null : [Number(over[1]), Number(over[2] ?? over[1])],
    lines: under.slice(at + 1, next < 0 ? undefined : next).map((l) => l.slice(4)),
  };
}

/** Slide n's file with what the entry gives written in it. */
export function done(file: string, n: number, t: ToldLines): void {
  const path = join(slidePath(file, n));
  const lines = readFileSync(path, "utf8").split("\n");
  if (t.over !== null) lines.splice(t.over[0] - 1, t.over[1] - t.over[0] + 1, ...t.lines);
  if (t.layout !== null) lines[0] = (lines[0] ?? "").replace(/layout "[^"]*"/u, `layout "${t.layout}"`);
  writeFileSync(path, lines.join("\n"));
}
