// A new table written `[no lines]` lays out words, as two names over room to sign: its first row is a row like the
// others, with no shade, no bold and no repeat of a header row, whether the document has tables of its own or not.
// [header row] on its line, or a style it names, gives it one, and so does a table with no lines it is made like.
import { readFileSync, writeFileSync } from "node:fs";
import { dirname, join } from "node:path";
import { afterEach, describe, expect, it } from "vitest";
import { DEFAULT_LIMITS, openPackage, partXml } from "@agentic-office/service/core";
import { runAo } from "./cli.ts";
import { removeCopies, written } from "./testing/files.ts";

afterEach(removeCopies);

const NO_RENDERER = { PATH: "" };

const bodyOf = (file: string): string[] =>
  readFileSync(join(`${file}.ao`, "body.md"), "utf8").trimEnd().split("\n");

async function saved(file: string, lines: (was: string[]) => string[]): Promise<string> {
  writeFileSync(join(`${file}.ao`, "body.md"), `${lines(bodyOf(file)).join("\n")}\n`);
  const r = await runAo(["save", file], NO_RENDERER);
  expect(r.exit, r.text).toBe(0);
  return r.text;
}

/** Each table of the saved file, as markup. */
function tables(file: string): string[] {
  const opened = openPackage(new Uint8Array(readFileSync(file)), DEFAULT_LIMITS, ["wordprocessing"]);
  if (!opened.ok) throw new Error(opened.refusal.detail);
  const read = partXml(opened.doc, "/word/document.xml");
  return read?.ok === true ? (read.xml.text.match(/<w:tbl>.*?<\/w:tbl>/gsu) ?? []) : [];
}

const SIGNERS = ["| Dagny Vik | Tove Bye |", "| | |", "| | |"];
const FARES = ["| Ferry | Fare |", "| Early | 12 |", "| Late | 15 |"];
/** What sets a header row apart: its repeat, its shade, its bold. */
const dress = (table = ""): string[] => table.match(/<w:tblHeader\/>|<w:shd [^>]*>|<w:b\/>/gu) ?? [];

async function made(...lines: string[]): Promise<{ file: string; text: string }> {
  const file = join(dirname(written("seed.txt", new Uint8Array())), "note.docx");
  expect((await runAo(["new", file], NO_RENDERER)).exit).toBe(0);
  return { file, text: await saved(file, ([first = "", end = ""]) => [`${first} Signed`, ...lines, end]) };
}

describe("the first row of a new table written no lines", () => {
  it("is a row like the others in a file with no table", async () => {
    const { file, text } = await made("[no lines · widths 234, 234 pt · rows 22 mm] ⟦table⟧", ...SIGNERS);
    const [table] = tables(file);
    expect(dress(table)).toEqual([]);
    expect(table).not.toMatch(/w:firstRow="1"/u);
    expect(text).toContain("it has no header row, as its line says no lines ([header row] on its line makes its first row one)");
    expect(text).not.toContain("shaded");
  });

  it("is a row like the others beside a table of the document's with a header row", async () => {
    const { file } = await made(...FARES, "Signed by", "[no lines] ⟦table⟧", ...SIGNERS);
    const [fares, signers] = tables(file);
    expect(dress(fares)).not.toEqual([]);
    expect(dress(signers)).toEqual([]);
  });

  it("is a header row where its line says so", async () => {
    const { file } = await made("[no lines · header row] ⟦table⟧", ...FARES);
    expect(tables(file)[0]).toContain("<w:tblHeader/>");
  });
});
