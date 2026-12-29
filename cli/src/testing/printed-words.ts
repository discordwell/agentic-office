// What a saved PDF's pages print, as PDFium reads it: each word with where it stands and the font, size and colour it is
// drawn in. Test code only.
import { readFileSync, rmSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { pdfiumEngine, pdfiumHere } from "@agentic-office/runtime/pdf";
import { openPdf } from "@agentic-office/service/core/pdf/read";
import { runAo } from "../cli.ts";

export interface PrintedWord {
  readonly text: string;
  readonly x0: number;
  readonly x1: number;
  /** Its baseline, from the page's top. */
  readonly y: number;
  readonly font: string;
  readonly size: number;
  readonly colour: string;
}
const pdfium = pdfiumEngine(pdfiumHere());
const tenth = (n: number): number => Math.round(n * 10) / 10;

/** The words page `page` (from 1) prints, in the order its content draws them. */
export async function printedWords(file: string, page = 1): Promise<PrintedWord[]> {
  const r = await openPdf(new Uint8Array(readFileSync(file)), pdfium);
  if (!r.ok) throw new Error(`${file} does not open: ${r.refusal.reason}`);
  const chars = await r.engine.chars(page - 1);
  r.engine.close();
  const words: PrintedWord[] = [];
  let open = false;
  for (const c of chars) {
    const last = words.at(-1);
    if (c.ch.trim() === "") open = false;
    else if (open && last !== undefined && Math.abs(last.y - c.origin.y) < 0.5) words[words.length - 1] = { ...last, text: last.text + c.ch, x1: tenth(c.rect.x1) };
    else {
      words.push({ text: c.ch, x0: tenth(c.origin.x), x1: tenth(c.rect.x1), y: tenth(c.origin.y), font: c.font, size: tenth(c.size), colour: c.color });
      open = true;
    }
  }
  return words;
}
/** The page's words as one text. */
export const printedText = async (file: string, page = 1): Promise<string> => (await printedWords(file, page)).map((w) => w.text).join(" ");
export async function wordAt(file: string, text: string, page = 1): Promise<PrintedWord> {
  const word = (await printedWords(file, page)).find((w) => w.text === text);
  if (word === undefined) throw new Error(`no word "${text}" in: ${await printedText(file, page)}`);
  return word;
}

/** `file` opened, a file of its folder put through `edit`, line by line, and saved: the save's answer. */
export async function linesMade(file: string, edit: (lines: string[]) => string[], path = "pages/01.md", env: NodeJS.ProcessEnv = {}): Promise<{ readonly exit: number; readonly text: string }> {
  const open = await runAo(["open", file], env);
  if (open.exit !== 0) throw new Error(open.text);
  const at = join(`${file}.ao`, path);
  const lines = readFileSync(at, "utf8").trimEnd().split("\n");
  // As an editor does that puts its new file in the place of one that is only to be read.
  rmSync(at);
  writeFileSync(at, `${edit(lines).join("\n")}\n`);
  return runAo(["save", file], env);
}
