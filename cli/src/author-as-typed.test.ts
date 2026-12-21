// The author a command names signs as it was typed, brackets and all, in each format ao signs in: a PDF's new note, a
// Word file's new comment and tracked change, a workbook's new note, by the command line and by ao mcp. Word labels a
// comment with its author's initials, made from the words before the first bracket.
import { readFileSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { XSheet } from "@agentic-office/bench/generator/xlsx";
import { DEFAULT_LIMITS, openPackage, packageParts, partBytes } from "@agentic-office/service/core";
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { aoServer } from "./mcp.ts";
import { bookFile } from "./testing/books.ts";
import { editBody, removeCopies, written } from "./testing/files.ts";
import { addNotes, letterPage } from "./testing/pdf-written.ts";
import { partText } from "./testing/word-notes.ts";
import { mainXml, wordFile } from "./testing/word.ts";

afterEach(removeCopies);

const NAMES: readonly (readonly [author: string, initials: string])[] = [
  ["Wenna Quarnby", "WQ"],
  ["Wenna Quarnby (Kilnholm)", "WQ"],
  ["(Kilnholm)", "K"],
];
const LINE = "The kiln was fired on Monday.";

async function signed(file: string, edit: () => void, author: string, more: readonly string[] = []) {
  const opened = await runAo(["open", file, ...more], {});
  expect(opened.exit, opened.text).toBe(0);
  edit();
  const saved = await runAo(["save", file, "--author", author], {});
  expect(saved.exit, saved.text).toBe(0);
  return saved.text;
}

const pdfFile = (): string =>
  written("Kiln log.pdf", letterPage([`0 g BT /F1 11 Tf 72 700 Td (${LINE}) Tj ET`]));
/** The /T of the highlight a save added, its escapes undone. */
const highlighter = (file: string): string => {
  const mark = readFileSync(file, "latin1")
    .split("endobj")
    .find((o) => /\/Subtype\s*\/Highlight\b/u.test(o));
  return (/\/T\s*\(((?:\\.|[^\\)])*)\)/u.exec(mark ?? "")?.[1] ?? "").replace(/\\(.)/gu, "$1");
};

describe.each(NAMES)("the author typed as %s", (author, initials) => {
  it("signs a PDF's new note whole", async () => {
    const file = pdfFile();
    const note = 'on page 1 "fired on Monday": On Tuesday, by the shed book.';
    const said = await signed(file, () => addNotes(file, [note]), author);
    expect(highlighter(file)).toBe(author);
    expect(said).toContain(`The new notes are signed "${author}".`);
  });

  it("signs a Word file's new comment and tracked change whole, the comment's initials from its words", async () => {
    const file = wordFile("Kiln log.docx", `<w:p><w:r><w:t>${LINE}</w:t></w:r></w:p>`);
    const edit = () =>
      editBody(file, (ls) =>
        ls.flatMap((l) =>
          l.includes("Monday")
            ? [l.replace("Monday", "Tuesday"), '  ↳ comment on "kiln": Which kiln?']
            : [l],
        ),
      );
    await signed(file, edit, author, ["--track"]);
    const comment = /<w:comment [^>]*>/u.exec(partText(file, "/word/comments.xml"))?.[0] ?? "";
    expect(comment).toContain(`w:author="${author}"`);
    expect(comment).toContain(`w:initials="${initials}"`);
    expect(new Set([...mainXml(file).matchAll(/w:author="([^"]*)"/gu)].map((m) => m[1]))).toEqual(
      new Set([author]),
    );
  });

  it("signs a workbook's new note whole", async () => {
    const file = bookFile("Kiln log.xlsx", [new XSheet("Firings")]);
    const sheet = join(`${file}.ao`, "sheets", "Firings.md");
    const lines = `B2: 4\n  note on B2 by ${author}: Counted twice.\n`;
    await signed(file, () => writeFileSync(sheet, lines), author);
    const book = openPackage(new Uint8Array(readFileSync(file)), DEFAULT_LIMITS, ["spreadsheet"]);
    if (!book.ok) throw new Error("the saved workbook does not open");
    const part = packageParts(book.doc).find((p) => /comments\d*\.xml$/u.test(p.name));
    const read = part === undefined ? undefined : partBytes(book.doc, part.name);
    const xml = read?.ok === true ? new TextDecoder().decode(read.bytes) : "";
    expect([...xml.matchAll(/<author>([^<]*)</gu)].map((m) => m[1])).toEqual([author]);
  });
});

it("signs whole the author ao mcp's save is given", async () => {
  const s = aoServer({});
  try {
    const file = pdfFile();
    await s.service.call("open", { path: file });
    addNotes(file, ['on page 1 "fired on Monday": On Tuesday, by the shed book.']);
    const author = "Wenna Quarnby (Kilnholm)";
    const answer = await s.service.call("save", { path: file, author });
    expect(answer.text).toContain(`The new notes are signed "${author}".`);
    expect(highlighter(file)).toBe(author);
  } finally {
    await s.close();
  }
});
