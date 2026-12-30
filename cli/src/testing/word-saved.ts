// A Word file opened by the command, lines of its folder typed otherwise, and its save, all in this process.
import { existsSync, readFileSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { bare } from "../../../calls/src/testing/word-folder.ts";
import { runAo } from "../cli.ts";
import { bodyLines, editBody, written } from "./files.ts";

export type Edit = (lines: string[]) => string[];
export interface OnDisk {
  readonly path: string;
  readonly exit: number;
  readonly said: string;
  readonly bytes: Uint8Array;
  /** The lines of the text that the folder has now, without names; the last section's line is left out. */
  readonly lines: readonly string[];
  /** A file of the folder as it is now, "" for none. */
  text(path: string): string;
}
export const bytesOf = (path: string): Uint8Array => new Uint8Array(readFileSync(path));
export const linesOn = (path: string): string[] => bodyLines(path).map((l) => bare(l)).filter((l) => l !== "" && !l.endsWith("⟦end of the document⟧"));
export const textIn = (path: string, name: string): string => (existsSync(join(`${path}.ao`, name)) ? readFileSync(join(`${path}.ao`, name), "utf8") : "");

/** A file laid out by `ao open`: its path. */
export async function openedOn(bytes: Uint8Array, name = "Rules.docx", ...flags: string[]): Promise<string> {
  const path = written(name, bytes);
  const r = await runAo(["open", path, ...flags], {});
  if (r.exit !== 0) throw new Error(r.text);
  return path;
}
/** The save of a file laid out, once its text, or files of its folder by their names, are typed otherwise. */
export async function savedOn(path: string, typed: Edit | Readonly<Record<string, Edit>> = (l) => l, ...flags: string[]): Promise<OnDisk> {
  if (typeof typed === "function") editBody(path, typed);
  else for (const [name, edit] of Object.entries(typed)) writeFileSync(join(`${path}.ao`, name), edit(textIn(path, name).split("\n")).join("\n"));
  const r = await runAo(["save", path, ...flags], {});
  return { path, exit: r.exit, said: r.text, bytes: bytesOf(path), lines: linesOn(path), text: (name) => textIn(path, name) };
}
