// A new Word file with the lines and style lines a test types in its folder, unsaved.
import { readFileSync, rmSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { expect } from "vitest";
import { runAo } from "../cli.ts";
import { editBody, written } from "./files.ts";
/** `rows` typed in the folder's styles.md after its no-marker line. */
export function typeRows(file: string, rows: readonly string[]): void {
  const path = join(`${file}.ao`, "styles.md");
  const had = readFileSync(path, "utf8").split("\n");
  const at = had.findIndex((l) => l.startsWith("no marker")) + 1;
  writeFileSync(path, [...had.slice(0, at), ...rows, ...had.slice(at)].join("\n"));
}

/** A new file `name` whose body is `lines` and whose styles.md has `rows`. */
export async function newFile(
  name: string,
  lines: readonly string[],
  rows: readonly string[] = [],
): Promise<string> {
  const file = written(name, new Uint8Array());
  rmSync(file);
  expect((await runAo(["new", file], {})).exit).toBe(0);
  editBody(file, (ls) => [
    `${(ls[0] ?? "").trim()} ${lines[0] ?? ""}`,
    ...lines.slice(1),
    ...ls.filter((l) => l.includes("⟦end of")),
  ]);
  typeRows(file, rows);
  return file;
}

