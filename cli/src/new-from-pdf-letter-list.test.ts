// ao new <file.docx> --from <file.pdf>: a list whose bullet is the letter "o" in the text's own font, as programs that
// have no sign for one print it, is a list of the Word file; a line of Portuguese that starts with the word "o" is not.
import { afterAll, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { drawnPdf, justified, words } from "./testing/drawn-pdf.ts";
import { removeCopies, written } from "./testing/files.ts";
import { wordFactsOf } from "./testing/pdf-word.ts";

afterAll(removeCopies);
const MS = 120_000;

/** The Word file's paragraphs, a list's by its level before it. */
async function made(name: string, ops: readonly string[]): Promise<string[]> {
  const pdf = written(name, drawnPdf([ops]));
  const docx = pdf.replace(/\.pdf$/u, ".docx");
  const out = await runAo(["new", docx, "--from", pdf], { PATH: "" });
  expect(out.exit, out.text).toBe(0);
  return wordFactsOf(docx).paragraphs.map((p) => (p.level === null ? p.text : `${p.level}: ${p.text}`));
}

it("a list marked with the letter o is a list, its longer items whole", async () => {
  expect(
    await made("shed.pdf", [
      words(72, 80, "What the shed holds when the season ends:"),
      words(90, 98, "o salt for the ice on the steps"),
      words(90, 112, "o two lamps"),
      words(90, 126, "o the long rope, which goes back to the ferry as soon as the ice is off the river and"),
      words(90, 140, "the landing stage has been put out again"),
      words(90, 154, "o a ladder"),
      words(72, 176, "Ask at the gate for the key."),
    ]),
  ).toEqual([
    "What the shed holds when the season ends:",
    "0: salt for the ice on the steps",
    "0: two lamps",
    "0: the long rope, which goes back to the ferry as soon as the ice is off the river and the landing stage has been put out again",
    "0: a ladder",
    "Ask at the gate for the key.",
  ]);
}, MS);

it("a line of text that starts with the word o is text", async () => {
  expect(
    await made("barco.pdf", justified(80, [
      "Quando o rio sobe na primavera, o guarda leva",
      "o barco para o cais de cima, onde fica preso, e",
      "o deixa ali, porque a corrente leva tudo o que",
      "o vento solta. No outono o barco volta.",
    ])),
  ).toEqual([
    "Quando o rio sobe na primavera, o guarda leva o barco para o cais de cima, onde fica preso, e o deixa ali, porque a corrente leva tudo o que o vento solta. No outono o barco volta.",
  ]);
}, MS);
