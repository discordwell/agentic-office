// A deck's folder as the deck folder's tests read and edit it: ao with no renderer, a slide's file, one line of it
// rewritten, the file read anew through a copy, and the speaker notes.
import { readdirSync, readFileSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { runAo } from "../cli.ts";
import { copied } from "./files.ts";

export const ao = (...args: string[]): Promise<{ exit: number; text: string }> =>
  runAo(args, { PATH: "" });

export function slidePath(file: string, n: number): string {
  const dir = join(`${file}.ao`, "slides");
  const name = readdirSync(dir).find((x) => x.startsWith(`${String(n).padStart(2, "0")}-`));
  if (name === undefined) throw new Error(`no file for slide ${n}`);
  return join(dir, name);
}

/** The first line of slide n's file that `find` matches, rewritten by `to`. */
export function edit(file: string, n: number, find: RegExp, to: (line: string) => string): void {
  const path = slidePath(file, n);
  const lines = readFileSync(path, "utf8").split("\n");
  const k = lines.findIndex((l) => find.test(l));
  if (k < 0) throw new Error(`${String(find)} is on no line of slide ${n}`);
  lines[k] = to(lines[k] ?? "");
  writeFileSync(path, lines.join("\n"));
}

/** A new piece's line added to slide n's file, before its notes or at its end. */
export function pieceAdded(file: string, n: number, line: string): void {
  const path = slidePath(file, n);
  const text = readFileSync(path, "utf8");
  writeFileSync(
    path,
    /^notes \{/mu.test(text)
      ? text.replace(/^notes \{/mu, `${line}\nnotes {`)
      : `${text.trimEnd()}\n${line}\n`,
  );
}

/** Slide n's file in a copy of the deck opened afresh, which reads the file anew. */
export async function reread(file: string, n: number): Promise<string> {
  const copy = copied(file, "Copy.pptx");
  await ao("open", copy);
  return readFileSync(slidePath(copy, n), "utf8");
}

/** The first slide whose file `find` matches. */
export function slideWith(file: string, find: RegExp): number {
  const count = readdirSync(join(`${file}.ao`, "slides")).length;
  for (let n = 1; n <= count; n++)
    if (find.test(readFileSync(slidePath(file, n), "utf8"))) return n;
  throw new Error(`no slide's file matches ${String(find)}`);
}

/** The slide that holds speaker notes, and its notes' first paragraph line. */
export const notesLine = (file: string): { readonly n: number; readonly line: RegExp } => ({
  n: slideWith(file, /^notes \{[a-z0-9]+\}:\n {2}\{[a-z0-9]+\} \S/mu),
  line: /^ {2}\{[a-z0-9]+\} \S/u,
});

/** The lines after the notes head of a slide's file. */
export const notesOf = (text: string): string => text.slice(text.indexOf("\nnotes {"));
