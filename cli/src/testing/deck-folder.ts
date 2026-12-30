// A deck's folder on the disk as tests read and edit it: ao with no renderer, a slide's file, one line of it rewritten or
// added, and the file read anew through a copy.
import { readdirSync, readFileSync, writeFileSync } from "node:fs";
import { join } from "node:path";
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

