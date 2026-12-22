// What a saved PDF's pages print, as PDFium reads it: each word with where it starts and ends on its baseline and the
// font, size and colour it is drawn in; and every content stream the file still holds, to look for words it should not. Test
// code only.
import { readFileSync, rmSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { decodePng } from "@agentic-office/service/core/pdf/projection";
import { openPdf } from "@agentic-office/service/core/pdf/read";
import { limitOf } from "../limit.ts";
import { aoPorts } from "../ports.ts";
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

const tenth = (n: number): number => Math.round(n * 10) / 10;

/** The words page `page` (from 1) prints, in the order its content draws them. */
export async function printedWords(file: string, page = 1): Promise<PrintedWord[]> {
  const ports = aoPorts({}, null, limitOf({}));
  try {
    const r = await openPdf(new Uint8Array(readFileSync(file)), ports.of("pdf").pdfium);
    if (!r.ok) throw new Error(`${file} does not open: ${r.refusal.reason}`);
    const chars = await r.engine.chars(page - 1);
    r.engine.close();
    const words: { text: string; x0: number; x1: number; y: number; font: string; size: number; colour: string }[] = [];
    let open = false;
    for (const c of chars) {
      if (c.ch.trim() === "") {
        open = false;
        continue;
      }
      const last = words.at(-1);
      if (open && last !== undefined && Math.abs(last.y - c.origin.y) < 0.5) {
        last.text += c.ch;
        last.x1 = tenth(c.rect.x1);
      } else words.push({ text: c.ch, x0: tenth(c.origin.x), x1: tenth(c.rect.x1), y: tenth(c.origin.y), font: c.font, size: tenth(c.size), colour: c.color });
      open = true;
    }
    return words;
  } finally {
    await ports.close();
  }
}

/** The page's words as one text. */
export const printedText = async (file: string, page = 1): Promise<string> =>
  (await printedWords(file, page)).map((w) => w.text).join(" ");

export async function wordAt(file: string, text: string, page = 1): Promise<PrintedWord> {
  const words = await printedWords(file, page);
  const word = words.find((w) => w.text === text);
  if (word === undefined) throw new Error(`no word "${text}" in: ${words.map((w) => w.text).join(" ")}`);
  return word;
}

/** `file` opened, `old` made `now` in the file of page `page`, and saved: the save's answer. */
export async function wordsMade(
  file: string,
  changes: readonly (readonly [string, string])[],
  page = "01",
): Promise<{ readonly exit: number; readonly text: string }> {
  const open = await runAo(["open", file], {});
  if (open.exit !== 0) throw new Error(open.text);
  const path = join(`${file}.ao`, "pages", `${page}.md`);
  let text = readFileSync(path, "utf8");
  for (const [old, now] of changes) {
    if (!text.includes(old)) throw new Error(`${path} does not hold "${old}": ${text}`);
    text = text.replace(old, () => now);
  }
  // As an editor does that renames its new file over a read-only one.
  rmSync(path);
  writeFileSync(path, text);
  return runAo(["save", file], {});
}

/** How much of a box of the page, in points from its top left, is dark when PDFium draws it, 0 to 1. */
export async function inkOf(file: string, box: { x0: number; top: number; x1: number; bottom: number }, page = 1): Promise<number> {
  const ports = aoPorts({}, null, limitOf({}));
  try {
    const r = await openPdf(new Uint8Array(readFileSync(file)), ports.of("pdf").pdfium);
    if (!r.ok) throw new Error(`${file} does not open: ${r.refusal.reason}`);
    const { width, height, rgb } = decodePng(
      await r.engine.render(page - 1, { longSidePx: 800, clip: box, withForms: true }),
    );
    r.engine.close();
    let dark = 0;
    for (let k = 0; k < width * height; k++) if ((rgb[3 * k] ?? 255) + (rgb[3 * k + 1] ?? 255) + (rgb[3 * k + 2] ?? 255) < 500) dark++;
    return dark / (width * height);
  } finally {
    await ports.close();
  }
}

/** `file` opened, the file of page `page` put through `edit`, line by line, and saved: the save's answer. */
export async function linesMade(
  file: string,
  edit: (lines: string[]) => string[],
  page = "01",
): Promise<{ readonly exit: number; readonly text: string }> {
  const open = await runAo(["open", file], {});
  if (open.exit !== 0) throw new Error(open.text);
  const path = join(`${file}.ao`, "pages", `${page}.md`);
  const lines = readFileSync(path, "utf8").trimEnd().split("\n");
  rmSync(path);
  writeFileSync(path, `${edit(lines).join("\n")}\n`);
  return runAo(["save", file], {});
}
