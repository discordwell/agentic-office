// ao new <file.docx> --from <file.pdf>: the file's page is the PDF's, whatever language its words are in, when it is
// made and at the next save, where a new blank file takes the paper of its words' country. The page is drawn by hand on
// Letter paper, 612 pt by 792, with words of German, whose countries print on A4.
import { afterAll, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { drawnPdf, words } from "./testing/drawn-pdf.ts";
import { editBody, removeCopies, written } from "./testing/files.ts";
import { mainXml } from "./testing/word.ts";

afterAll(removeCopies);

it("a Letter page of German words stays on Letter", async () => {
  const lines = [
    "Der Steg wird jeden Morgen um sieben Uhr von dem Wart geöffnet,",
    "und die Boote werden am Abend wieder an die Leine gelegt.",
    "Wer ein Boot nimmt, schreibt seinen Namen in das Buch.",
  ];
  const pdf = written("drawn.pdf", drawnPdf([lines.map((l, k) => words(72, 80 + 14 * k, l, "F 11"))]));
  const docx = pdf.replace(/\.pdf$/u, ".docx");
  const paper = (): string => /<w:pgSz [^>]*>/u.exec(mainXml(docx))?.[0] ?? "";
  const made = await runAo(["new", docx, "--from", pdf], { PATH: "" });
  expect(made.exit, made.text).toBe(0);
  expect(made.text).toContain("Letter portrait");
  expect(paper()).toContain('w:w="12240"');
  editBody(docx, (ls) => ls.flatMap((l) => (l.includes("⟦end of the document⟧") ? ["Im Winter bleibt der Steg geschlossen.", l] : [l])));
  const saved = await runAo(["save", docx], { PATH: "" });
  expect(saved.exit, saved.text).toBe(0);
  expect(paper()).toContain('w:w="12240"');
}, 120_000);
