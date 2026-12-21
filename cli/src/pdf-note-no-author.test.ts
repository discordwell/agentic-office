// A PDF note signed with an empty name, as some programs leave a note nobody signed, is one by no named author: notes.md
// lists it in those words, and the receipt of its removal names no one.
import { readFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { removeCopies, written } from "./testing/files.ts";
import { pdfBytes, stream } from "./testing/pdf-bytes.ts";
import { addNotes } from "./testing/pdf-written.ts";

afterEach(removeCopies);

const LINE = "The kiln was fired on Monday.";

describe("a PDF note whose author is empty", () => {
  const unsigned = (): string =>
    written(
      "Kiln log.pdf",
      pdfBytes([
        "<< /Type /Catalog /Pages 2 0 R >>",
        "<< /Type /Pages /Kids [3 0 R] /Count 1 >>",
        "<< /Type /Page /Parent 2 0 R /MediaBox [0 0 612 792] /Contents 4 0 R /Resources << /Font << /F1 5 0 R >> >> /Annots [6 0 R] >>",
        stream("", `0 g BT /F1 12 Tf 72 700 Td (${LINE}) Tj ET`),
        "<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica >>",
        "<< /Type /Annot /Subtype /Text /Rect [500 700 520 720] /T () /Contents (Which kiln was it?) /M (D:20261101090000Z) /NM (theirs) /P 3 0 R >>",
      ]),
    );
  const notesOf = (file: string): string[] =>
    readFileSync(join(`${file}.ao`, "notes.md"), "utf8").split("\n");

  it("is listed by no named author, and its removal names no one", async () => {
    const file = unsigned();
    expect((await runAo(["open", file], {})).exit).toBe(0);
    const line = notesOf(file).find((l) => l.includes("Which kiln")) ?? "";
    expect(line).toContain(", by no named author, 2026-11-01 (read only): Which kiln was it?");
    addNotes(file, [`remove {${/^\{(\w+)\}/u.exec(line)?.[1] ?? ""}}`]);
    const said = await runAo(["save", file], {});
    expect(said.exit, said.text).toBe(0);
    expect(said.text).toContain('a note removed on page 1: "Which kiln was it?"');
  });
});
