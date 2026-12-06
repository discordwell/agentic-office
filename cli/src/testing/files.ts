// Files for ao's tests, each in a folder of its own, and the folder's files read and edited as an agent's file tools
// would. The dev tasks' folder is tasks.ts's.
import { mkdtempSync, readFileSync, rmSync, writeFileSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";
import { runAo } from "../cli.ts";
import { filesUnder } from "@agentic-office/host/store";

const made: string[] = [];

/** Removes every folder the copies below made. */
export function removeCopies(): void {
  for (const d of made.splice(0)) rmSync(d, { recursive: true, force: true });
}

/** `bytes` written as `name` into a folder of its own. */
export function written(name: string, bytes: Uint8Array): string {
  const dir = mkdtempSync(join(tmpdir(), "ao-test-"));
  made.push(dir);
  const file = join(dir, name);
  writeFileSync(file, bytes);
  return file;
}

/** `from` copied as `name` into a folder of its own. */
export const copied = (from: string, name: string): string =>
  written(name, new Uint8Array(readFileSync(from)));

/** The folder's body files, by path. */
export const bodyFiles = (file: string): string[] =>
  filesUnder(`${file}.ao`).filter((p) => p === "body.md" || p.startsWith("body/"));

/** Every line of the body, file after file. */
export const bodyLines = (file: string): string[] =>
  bodyFiles(file).flatMap((p) => readFileSync(join(`${file}.ao`, p), "utf8").split("\n"));

/** Each body file's lines through `edit`, as an agent's editor leaves them. */
export function editBody(file: string, edit: (lines: string[]) => string[]): void {
  for (const p of bodyFiles(file)) {
    const path = join(`${file}.ao`, p);
    writeFileSync(path, edit(readFileSync(path, "utf8").split("\n")).join("\n"));
  }
}

/** The body's lines of a fresh layout of the file, on a copy opened by a second ao. */
export async function reopenedLines(file: string): Promise<string[]> {
  const copy = copied(file, "copy.docx");
  await runAo(["open", copy], {});
  return bodyLines(copy);
}

/** The lines after `after`'s line, with `added` between. */
export const inserted =
  (after: string, ...added: string[]) =>
  (lines: string[]): string[] => {
    const at = lines.findIndex((l) => l.includes(after));
    return at < 0 ? lines : [...lines.slice(0, at + 1), ...added, ...lines.slice(at + 1)];
  };
