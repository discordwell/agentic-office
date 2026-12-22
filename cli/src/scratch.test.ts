// Where an agent's scripts and scratch files go, said so it cannot be read two ways: every open names the folder by
// its full path, outside the person's folder, and asks for a request's edits and its save in one message; a save
// that finds a work/ folder inside the document's folder names where it belongs, keeps it, and is not failed by it.
import { existsSync, mkdirSync, readFileSync, writeFileSync } from "node:fs";
import { dirname, join } from "node:path";
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { copied, editBody, removeCopies, written } from "./testing/files.ts";
import { pdfBytes, stream } from "./testing/pdf-bytes.ts";
import { removeScratch, scratchNamed } from "./testing/scratch.ts";
import { TASKS } from "./testing/tasks.ts";
import { wordFile } from "./testing/word.ts";

afterEach(() => {
  removeScratch();
  removeCopies();
});

const NO_RENDERER = { PATH: "" };

/** A form of one text field, "Full name", as a form tool writes one. */
const nameForm = (): Uint8Array =>
  pdfBytes([
    "<< /Type /Catalog /Pages 2 0 R /AcroForm << /Fields [6 0 R] /DA (/Helv 0 Tf 0 g) /DR << /Font << /Helv 5 0 R >> >> >> >>",
    "<< /Type /Pages /Kids [3 0 R] /Count 1 >>",
    "<< /Type /Page /Parent 2 0 R /MediaBox [0 0 612 792] /Contents 4 0 R /Resources << /Font << /F1 5 0 R >> >> /Annots [6 0 R] >>",
    stream("", "BT /F1 10 Tf 40 704 Td (Full name) Tj ET"),
    "<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica /Encoding /WinAnsiEncoding >>",
    "<< /FT /Tx /T (name) /TU (Full name) /DA (/Helv 10 Tf 0 g) /Subtype /Widget /P 3 0 R /F 4 /Rect [200 700 400 718] >>",
  ]);

const at = (file: string, path: string): string => join(`${file}.ao`, path);
function editFile(file: string, path: string, edit: (text: string) => string): void {
  writeFileSync(at(file, path), edit(readFileSync(at(file, path), "utf8")));
}

/** Each format's file, and one edit of its folder that a save writes. */
const FORMATS: readonly {
  readonly kind: string;
  readonly make: () => string;
  readonly edit: (file: string) => void;
}[] = [
  {
    kind: "a Word file",
    make: () => wordFile("Memo.docx", "<w:p><w:r><w:t>Alpha.</w:t></w:r></w:p>"),
    edit: (file) => editBody(file, (ls) => ls.map((l) => l.replace(" Alpha.", " Alpha, again."))),
  },
  {
    kind: "a workbook",
    make: () => copied(join(TASKS, "q-budget-new-department/authored.xlsx"), "Budget.xlsx"),
    edit: (file) => {
      editFile(file, "book.md", (t) => `${t.trimEnd()}\nNotes\n`);
      writeFileSync(at(file, "sheets/Notes.md"), "A1: Assumptions checked\n");
    },
  },
  {
    kind: "a deck",
    make: () => copied(join(TASKS, "q-deck-add-from-data/authored.pptx"), "Deck.pptx"),
    edit: () => undefined,
  },
  {
    kind: "a PDF",
    make: () => written("Form.pdf", nameForm()),
    edit: (file) =>
      editFile(file, "fields.md", (t) =>
        t
          .split("\n")
          .map((l) =>
            l.startsWith("{") && l.includes("Full name")
              ? `${l.slice(0, l.lastIndexOf(":") + 1)} Ada Lovelace`
              : l,
          )
          .join("\n"),
      ),
  },
];

describe("where scripts and scratch files go", () => {
  for (const f of FORMATS)
    it(`the open of ${f.kind} names the scratch folder, outside the document's, by its full path, and one message for edits and save`, async () => {
      const file = f.make();
      const open = await runAo(["open", file], NO_RENDERER);
      expect(open.exit).toBe(0);
      const head = open.text.split("\n").slice(0, 3).join("\n");
      expect(scratchNamed(head).startsWith(dirname(file))).toBe(false);
      expect(head).toContain("in one message");
    });

  for (const f of FORMATS)
    it(`a save of ${f.kind} with work/ inside its folder keeps it and names where it goes`, async () => {
      const file = f.make();
      const open = await runAo(["open", file], NO_RENDERER);
      expect(open.exit).toBe(0);
      mkdirSync(at(file, "work"), { recursive: true });
      writeFileSync(at(file, "work/check.py"), "print('scratch')\n");
      f.edit(file);
      const saved = await runAo(["save", file], NO_RENDERER);
      expect({ exit: saved.exit, text: saved.text }).toMatchObject({ exit: 0 });
      expect(saved.text).toContain(`${scratchNamed(open.text)}/`);
      expect(saved.text).not.toContain("a save reads");
      expect(existsSync(at(file, "work/check.py"))).toBe(true);
    });
});
