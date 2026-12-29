// Notes of cells whose box ends before their words do. Excel does not grow the box to the note and shows no way to
// scroll it. openpyxl reads no box: every note of a workbook it saves comes back in one of 144 by 79 pixels.
import { packagePart, partBytes, relationshipsOf } from "../../core/index.ts";
import { boxField, noteShapes } from "../../core/refs/parts/note-shapes.ts";
import type { Note, SheetModel } from "../../core/sml/index.ts";
import type { OpenDocument } from "@agentic-office/contracts";

/** Tahoma 9 as Excel draws a note, in pixels: a character over English words, a line, and the margins of both sides. */
const [CHAR, LINE, PAD] = [6, 14, 8];
/** How much more than the box its words take before it is said: programs break lines each in its own way. */
const SPARE = 1.25;
/** The box that is asked for is as wide as this. */
const WIDE = 300;

interface Box {
  readonly width: number;
  readonly height: number;
}
/** A note whose words its box cuts off, and a box that holds them, in pixels. */
export interface ShortNote {
  readonly note: Note;
  readonly box: Box;
  readonly holds: Box;
}

const PIXELS: Readonly<Record<string, number>> = { px: 1, pt: 4 / 3, in: 96, cm: 96 / 2.54, mm: 96 / 25.4 };
function sizeIn(body: string, side: "width" | "height"): number | null {
  const m = new RegExp(`style\\s*=\\s*["'][^"']*(?<![\\w-])${side}\\s*:\\s*([\\d.]+)(px|pt|in|cm|mm)`, "u").exec(body);
  return m === null ? null : Number(m[1]) * (PIXELS[m[2] ?? ""] ?? 1);
}

/** A part's text as it stands: VML may be no well-formed XML. */
function textOf(doc: OpenDocument, part: string): string {
  const xml = packagePart(doc, part)?.xml?.text;
  const read = xml === undefined ? partBytes(doc, part) : undefined;
  return xml ?? (read?.ok === true ? new TextDecoder().decode(read.bytes) : "");
}

/** The box of each note of a sheet, by its cell. */
function boxesOf(doc: OpenDocument, sheet: SheetModel): Map<string, Box> {
  const out = new Map<string, Box>();
  for (const { type, part } of sheet.part === null ? [] : relationshipsOf(doc, sheet.part))
    for (const shape of type.endsWith("/vmlDrawing") && part !== null ? noteShapes(textOf(doc, part)) : []) {
      const [row, col] = [boxField(shape, "Row"), boxField(shape, "Column")];
      const [width, height] = [sizeIn(shape.body, "width"), sizeIn(shape.body, "height")];
      if (row !== null && col !== null && width !== null && height !== null) out.set(`${Number(row.value) + 1},${Number(col.value) + 1}`, { width, height });
    }
  return out;
}

const heightFor = (text: string, width: number): number => {
  const chars = Math.max(6, (width - PAD) / CHAR);
  return text.split("\n").reduce((n, l) => n + Math.max(1, Math.ceil(l.length / chars)), 0) * LINE + PAD;
};

/** The note a threaded comment leaves for programs that do not know threads. Excel shows the thread in its place. */
const OF_THREAD = /^\[Threaded comment\]/u;

export function shortNotes(doc: OpenDocument, sheet: SheetModel): ShortNote[] {
  const notes = sheet.notes.filter((n) => !n.threaded && n.text.trim() !== "" && !OF_THREAD.test(n.text));
  const boxes = notes.length === 0 ? new Map<string, Box>() : boxesOf(doc, sheet);
  return notes.flatMap((note) => {
    const box = boxes.get(`${note.at.row},${note.at.col}`);
    if (box === undefined || heightFor(note.text, box.width) <= box.height * SPARE) return [];
    return [{ note, box, holds: { width: WIDE, height: Math.ceil(heightFor(note.text, WIDE) / 10) * 10 + 10 } }];
  });
}
