// What a drawn page says is quoted as it is read: a line of Hebrew or Arabic, which a page draws from its right, starts
// at its first word, with the numbers and the words of other letters in it the right way round. A stand-in soffice
// answers with pages drawn by hand.
import { afterEach, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { cannedSoffice, removeCanned } from "./testing/canned-soffice.ts";
import { drawnPdf, fromRight, words } from "./testing/drawn-pdf.ts";
import { removeCopies, written } from "./testing/files.ts";
import { boxOf, smallDeck, titleOf } from "./testing/small-deck.ts";
import { wordFile } from "./testing/word.ts";

afterEach(() => {
  removeCopies();
  removeCanned();
});

const TITLE = "נוהל סגירת הרציף";
const LINE = "השער ליד Quay 5 נסגר בשעה 18:00 (גם בחורף).";
const title = fromRight(540, 90, [TITLE]);
const line = fromRight(540, 140, ["השער ליד ", "Quay 5", " נסגר בשעה ", "18:00", " (גם בחורף)."]);

it("a slide's first and last words are quoted from their first letter", async () => {
  const file = written("Quay.pptx", smallDeck("Quay", [
    { layout: "Title Only", pieces: [titleOf(TITLE), boxOf("Note 2", 2, LINE)] },
    { layout: "Title Only", pieces: [titleOf("Boats"), boxOf("Note 2", 2, "Shut the gate.")] },
  ]));
  const { env } = cannedSoffice([drawnPdf([[title, line], [words(72, 90, "Boats"), words(72, 140, "Shut the gate.")]])]);
  await runAo(["open", file], env);
  const { exit, text } = await runAo(["look", file], env);
  expect(exit, text).toBe(0);
  expect(text).toContain(`slide 1: "${TITLE}" … "${LINE}"`);
  expect(text).toContain('slide 2: "Boats" … "Shut the gate."');
});

it("a page's are, in a Word file", async () => {
  const p = (t: string): string => `<w:p><w:pPr><w:bidi/></w:pPr><w:r><w:rPr><w:rtl/></w:rPr><w:t>${t}</w:t></w:r></w:p>`;
  const file = wordFile("Gate rules.docx", `${p(TITLE)}${p(LINE)}`);
  const { env } = cannedSoffice([drawnPdf([[title, line]])]);
  await runAo(["open", file], env);
  const { exit, text } = await runAo(["look", file], env);
  expect(exit, text).toBe(0);
  expect(text).toContain(TITLE);
  expect(text).toContain(LINE);
});
