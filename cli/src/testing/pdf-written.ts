// What a test reads back of a saved PDF's printed notes, as the last definition of each object writes them: the text,
// the /Rect, the size and colour the /DA sets, the border's width, and the drawing; the answers ao wrote into its
// pages; and a page's own objects drawn as a test writes them. Test code only.
import { readFileSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { pdfBytes, stream } from "./pdf-bytes.ts";

export type Box = readonly [number, number, number, number];

export interface Printed {
  readonly text: string;
  readonly rect: Box;
  readonly size: number;
  /** What follows the size in the /DA: the fill colour's operands and operator. */
  readonly colour: string;
  readonly border: number | null;
  readonly drawing: string;
  /** The drawing's /BBox, and its /Matrix; null where it has none. */
  readonly bbox: Box;
  readonly matrix: readonly number[] | null;
}

const unescaped = (s: string): string => s.replace(/\\([()\\])/gu, "$1");

/** The saved file's objects by number, each at its last definition. */
function objectsOf(file: string): Map<number, string> {
  const objects = new Map<number, string>();
  for (const m of readFileSync(file, "latin1").matchAll(/(\d+) 0 obj\b([\s\S]*?)endobj/gu))
    objects.set(Number(m[1]), m[2] ?? "");
  return objects;
}

/** Every free-text annotation the saved file defines. */
export function printedNotes(file: string): Printed[] {
  const objects = objectsOf(file);
  return [...objects.values()].flatMap((body) => {
    if (!/\/Subtype\s*\/FreeText\b/u.test(body)) return [];
    const r = (/\/Rect\s*\[([^\]]*)\]/u.exec(body)?.[1] ?? "").trim().split(/\s+/u).map(Number);
    const da = /\/DA\s*\(\/Helv\s+([\d.]+)\s+Tf\s+([^)]*)\)/u.exec(body);
    const ap = /\/AP\s*<<\s*\/N\s+(\d+)\s+0\s+R/u.exec(body)?.[1];
    const w = /\/BS\s*<<\s*\/W\s+([\d.]+)/u.exec(body)?.[1];
    const form = objects.get(Number(ap)) ?? "";
    const drawing = /stream\r?\n([\s\S]*?)\r?\nendstream/u.exec(form)?.[1];
    const b = (/\/BBox\s*\[([^\]]*)\]/u.exec(form)?.[1] ?? "").trim().split(/\s+/u).map(Number);
    const m = /\/Matrix\s*\[([^\]]*)\]/u.exec(form)?.[1];
    return [
      {
        text: unescaped(/\/Contents\s*\(((?:\\.|[^\\)])*)\)/u.exec(body)?.[1] ?? ""),
        rect: [r[0] ?? 0, r[1] ?? 0, r[2] ?? 0, r[3] ?? 0] as const,
        size: Number(da?.[1] ?? "0"),
        colour: (da?.[2] ?? "").trim(),
        border: w === undefined ? null : Number(w),
        drawing: drawing ?? "",
        bbox: [b[0] ?? 0, b[1] ?? 0, b[2] ?? 0, b[3] ?? 0] as const,
        matrix: m === undefined ? null : m.trim().split(/\s+/u).map(Number),
      },
    ];
  });
}

/** An answer ao wrote into a page: its place's box, its text, its size, and each run with its baseline's start. */
export interface Answered {
  readonly box: Box;
  readonly text: string;
  readonly size: number;
  readonly runs: readonly { readonly x: number; readonly y: number; readonly s: string }[];
}

/** Each answer section ao's own content streams hold, which it writes uncompressed, on a page not turned. */
export const pageAnswers = (file: string): Answered[] =>
  [...readFileSync(file, "latin1").matchAll(/\/AOAnswer <<([^>]*)>> BDC\n([\s\S]*?)\nEMC/gu)].map(
    (m) => {
      const props = m[1] ?? "";
      const b = (/\/BBox \[([^\]]*)\]/u.exec(props)?.[1] ?? "").split(" ").map(Number);
      const body = m[2] ?? "";
      return {
        box: [b[0] ?? 0, b[1] ?? 0, b[2] ?? 0, b[3] ?? 0] as const,
        text: unescaped(/\/ActualText \(((?:\\.|[^\\)])*)\)/u.exec(props)?.[1] ?? ""),
        size: Number(/([\d.]+) Tf/u.exec(body)?.[1] ?? "0"),
        runs: [
          ...body.matchAll(
            /[\d.-]+ [\d.-]+ [\d.-]+ [\d.-]+ ([\d.-]+) ([\d.-]+) Tm \(((?:\\.|[^\\)])*)\) Tj/gu,
          ),
        ].map((r) => ({ x: Number(r[1]), y: Number(r[2]), s: unescaped(r[3] ?? "") })),
      };
    },
  );

/** How many sticky notes, /Text annotations, the saved file defines. */
export const stickyCount = (file: string): number =>
  [...objectsOf(file).values()].filter((b) => /\/Subtype\s*\/Text\b/u.test(b)).length;

/** The baseline of a printed note's first line in the page's space: its box's foot and the first line's offset. */
export function firstBaseline(n: Printed): number {
  const y = /1 0 0 1 [\d.-]+ ([\d.-]+) Tm/u.exec(n.drawing)?.[1];
  return n.rect[1] + Number(y ?? "NaN");
}

/** A Letter page drawing `content`, Helvetica as /F1. */
export const letterPage = (content: readonly string[]): Uint8Array =>
  pdfBytes([
    "<< /Type /Catalog /Pages 2 0 R >>",
    "<< /Type /Pages /Kids [3 0 R] /Count 1 >>",
    "<< /Type /Page /Parent 2 0 R /MediaBox [0 0 612 792] /Contents 4 0 R /Resources << /Font << /F1 5 0 R >> >> >>",
    stream("", content.join("\n")),
    "<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica /Encoding /WinAnsiEncoding >>",
  ]);

/** Lines appended to the folder's notes.md, as an agent's editor leaves them. */
export function addNotes(file: string, lines: readonly string[]): void {
  const path = join(`${file}.ao`, "notes.md");
  writeFileSync(path, `${readFileSync(path, "utf8").trimEnd()}\n${lines.join("\n")}\n`);
}

/** The anchors of the black boxes pages/NN.md lists for page `n`, in its order. */
export const boxAnchors = (file: string, n: number): string[] =>
  [
    ...readFileSync(
      join(`${file}.ao`, "pages", `${String(n).padStart(2, "0")}.md`),
      "utf8",
    ).matchAll(/^\{([^}]+)\} \(a black box/gmu),
  ].map((m) => m[1] ?? "");
