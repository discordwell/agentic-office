// Files for ao's tests, each in a folder of its own, and the folder's files read and edited as an agent's file tools
// would. The dev tasks' folder is tasks.ts's.
import { existsSync, mkdtempSync, readdirSync, readFileSync, rmSync, writeFileSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";
import { runAo } from "../cli.ts";
import { pathsOf } from "@agentic-office/host/state";
import { filesUnder } from "@agentic-office/host/store";
import { scratchOf } from "../scratch.ts";

const made: string[] = [];

/** The folder for scratch files of a document left open in `dir`, by the name of its own folder there. */
function scratchLeft(dir: string, name: string): string[] {
  try {
    return name.endsWith(".ao") ? [scratchOf(pathsOf(join(dir, name.slice(0, -3))))] : [];
  } catch {
    // A test damaged the state that says where it is.
    return [];
  }
}

/** Removes every folder the copies below made, and the scratch folders of the documents left open there. */
export function removeCopies(): void {
  for (const d of made.splice(0)) {
    const scratch = existsSync(d) ? readdirSync(d).flatMap((name) => scratchLeft(d, name)) : [];
    for (const dir of [...scratch, d]) rmSync(dir, { recursive: true, force: true });
  }
}

/** The scratch folder that an answer names, by its full path; `removeCopies` removes it too. */
export function scratchNamed(text: string): string {
  const [, place] = /(\/\S*\/ao-work-[0-9a-f]+)\//u.exec(text) ?? [];
  if (place === undefined) throw new Error(`no scratch folder of ao's is named in:\n${text}`);
  made.push(place);
  return place;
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
