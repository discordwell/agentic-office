// The commands run on PDFs in a folder of their own, as a person has them, and what they leave there.
import { readFileSync, rmSync, writeFileSync } from "node:fs";
import { dirname, join } from "node:path";
import { pdf, textField, type Page } from "@agentic-office/calls/pdf/testing/pdf";
import { runAo } from "../../cli.ts";
import { besides } from "../../testing/page-files.ts";

/** A page of these lines. */
export const page = (...lines: string[]): Page => ({ text: lines.map((words, k) => ({ at: [72, 100 + 40 * k], words })) });
export const LEASE: Uint8Array = pdf([
  { ...page("Rent rises in May.", "The deposit is two months.", "Keeper"), on: [{ box: [160, 168, 200, 16], keys: textField("keeper", "Heron") }] },
  page("Boats leave at nine."),
]);
export const ao = (...args: string[]): Promise<{ exit: number; text: string }> => runAo(args, {});
export const bytesOf = (file: string): Uint8Array => new Uint8Array(readFileSync(file));
/** The path of the first of these files, in a folder of their own. */
export const put = (files: Readonly<Record<string, Uint8Array>>): string => Object.values(besides(files))[0] ?? "";
export const beside = (file: string, name: string): string => join(dirname(file), name);
export const folder = (file: string, path: string): string => readFileSync(join(`${file}.ao`, path), "utf8");
export function edit(file: string, path: string, by: (text: string) => string): void {
  const text = by(folder(file, path));
  // As an editor does it, which puts a new file in the place of one that is only to be read.
  rmSync(join(`${file}.ao`, path));
  writeFileSync(join(`${file}.ao`, path), text);
}
