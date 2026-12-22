// Copies of one PDF that hold notes, for the tests of ao bring on a PDF, and what a test reads back of a written one:
// each page's annotations as the last definition of each object has them. Every object is written in plain text.
import { readFileSync } from "node:fs";
import { pdfBytes, stream } from "./pdf-bytes.ts";
import { scanDraw, scanImage } from "./page-files.ts";

/** An annotation's keys; `{page}` stands for its page's reference, `{a0}` for the copy's first annotation, and so on. */
export type NoteKeys = string;

export interface NotedPage {
  /** Each line's words, top to bottom; none for a scan. */
  readonly lines?: readonly string[];
  /** A scan: how much of its picture is dark, up to 40. */
  readonly scan?: number;
  /** The page's width, 612 unless given. */
  readonly width?: number;
  readonly notes?: readonly NoteKeys[];
}

/** The y of a page's `k`th line's baseline, from 0. */
export const lineY = (k: number): number => 700 - 40 * k;

/** A file of these pages. `looks`: appearance streams, which a note's keys name as `{l0}`, `{l1}`. */
export function notedPdf(pages: readonly NotedPage[], looks: readonly string[] = []): Uint8Array {
  const first = 4;
  const pageAt = (i: number): number => first + i * 3;
  const looksAt = first + pages.length * 3;
  const notesAt = looksAt + looks.length;
  const all = pages.flatMap((p, i) => (p.notes ?? []).map((keys) => ({ keys, page: i })));
  const named = (keys: string, page: number): string =>
    keys
      .replaceAll("{page}", `${pageAt(page)} 0 R`)
      .replace(/\{a(\d+)\}/gu, (_, n: string) => `${notesAt + Number(n)} 0 R`)
      .replace(/\{l(\d+)\}/gu, (_, n: string) => `${looksAt + Number(n)} 0 R`);
  const bodies = pages.flatMap((p, i) => {
    const at = pageAt(i);
    const mine = all.flatMap((a, k) => (a.page === i ? [`${notesAt + k} 0 R`] : []));
    const width = p.width ?? 612;
    const draw =
      p.scan === undefined
        ? (p.lines ?? []).map((l, k) => `BT /F1 12 Tf 72 ${lineY(k)} Td (${l}) Tj ET`).join("\n")
        : scanDraw(width, 792);
    return [
      `<< /Type /Page /Parent 2 0 R /MediaBox [0 0 ${width} 792] /Contents ${at + 1} 0 R /Resources << /Font << /F1 3 0 R >> /XObject << /Scan ${at + 2} 0 R >> >>${mine.length === 0 ? "" : ` /Annots [${mine.join(" ")}]`} >>`,
      stream("", draw),
      p.scan === undefined ? "null" : scanImage(40, p.scan),
    ];
  });
  return pdfBytes([
    "<< /Type /Catalog /Pages 2 0 R >>",
    `<< /Type /Pages /Kids [${pages.map((_, i) => `${pageAt(i)} 0 R`).join(" ")}] /Count ${pages.length} >>`,
    "<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica /Encoding /WinAnsiEncoding >>",
    ...bodies,
    ...looks.map((data) => stream("/Type /XObject /Subtype /Form /BBox [0 0 100 14]", data)),
    ...all.map((a) => named(`<< /Type /Annot /P {page} ${a.keys} >>`, a.page)),
  ]);
}

/** A sticky note's keys. */
export const sticky = (
  o: { readonly y: number; readonly by: string; readonly text: string; readonly more?: string },
): NoteKeys =>
  `/Subtype /Text /Rect [540 ${o.y} 560 ${o.y + 20}] /Contents (${o.text}) /T (${o.by}) /F 28 ${o.more ?? ""}`;

/** One annotation read back: its object, its place in its page's list and its keys' text. */
export interface NoteRead {
  readonly num: number;
  readonly body: string;
  /** A key's value as written, its spaces squeezed: `(Nettie)`, `[0 0.5 1]`, `/Text`, `12 0 R`; "" for none. */
  readonly key: (name: string) => string;
}

const VALUE = String.raw`(\((?:\\.|[^\\()])*\)|\[[^\]]*\]|<<[\s\S]*?>>|\/[^\s/<>[\]()]+|\d+ 0 R|[\w.+-]+)`;

/** The objects of a file by number, each at its last definition. */
export function objectsIn(file: string): Map<number, string> {
  const out = new Map<number, string>();
  for (const m of readFileSync(file, "latin1").matchAll(/(\d+) 0 obj\b([\s\S]*?)endobj/gu))
    out.set(Number(m[1]), (m[2] ?? "").trim());
  return out;
}

/** The annotations page `n`, from 1, lists, in its order. */
export function notesOn(file: string, n: number): NoteRead[] {
  const objects = objectsIn(file);
  const kids = /\/Kids\s*\[([^\]]*)\]/u.exec(objects.get(2) ?? "")?.[1] ?? "";
  const page = objects.get(Number(kids.trim().split(/\s+0\s+R\s*/u)[n - 1])) ?? "";
  const list = /\/Annots\s*\[([^\]]*)\]/u.exec(page)?.[1] ?? "";
  return [...list.matchAll(/(\d+) 0 R/gu)].map((m) => {
    const num = Number(m[1]);
    const body = objects.get(num) ?? "";
    const key = (name: string): string =>
      (new RegExp(String.raw`\/${name}(?![A-Za-z])\s*${VALUE}`, "u").exec(body)?.[1] ?? "")
        .replace(/\s+/gu, " ")
        .replace(/^\[ | \]$/gu, (b) => b.trim());
    return { num, body, key };
  });
}
