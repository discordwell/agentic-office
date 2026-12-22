// A new Word file with the lines and style lines a test types in its folder, unsaved.
import { readFileSync, rmSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { expect } from "vitest";
import { runAo } from "../cli.ts";
import { editBody, written } from "./files.ts";
import { mainXml } from "./word.ts";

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

/** The style each paragraph of the saved file's body names, null for none, with its words. */
export const styled = (file: string): (readonly [string | null, string])[] =>
  [...mainXml(file).matchAll(/<w:p[ >][\s\S]*?<\/w:p>/gu)].map(([p]) => [
    /<w:pStyle w:val="([^"]+)"/u.exec(p)?.[1] ?? null,
    [...p.matchAll(/<w:t(?: [^>]*)?>([^<]*)<\/w:t>/gu)].map((m) => m[1]).join(""),
  ]);

/** The w:style element of `id` in the saved file's styles part. */
export const styleXml = (file: string, id: string): string =>
  new RegExp(`<w:style [^>]*w:styleId="${id}"[^>]*>[\\s\\S]*?</w:style>`, "u").exec(
    mainXml(file, "/word/styles.xml"),
  )?.[0] ?? "";
