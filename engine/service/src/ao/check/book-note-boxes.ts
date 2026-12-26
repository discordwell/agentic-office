// Notes of cells whose box ends before their words do. Excel does not grow the box to the note and shows no way to
// scroll it. openpyxl reads no box: every note of a workbook it saves comes back in one of 144 by 79 pixels, whatever
// a person had made of it, and a new one gets the same.
import { relationshipsOf } from "../../core/opc/index.ts";
import { boxField, noteShapes } from "../../core/refs/parts/note-shapes.ts";
import type { Note, SheetModel } from "../../core/sml/index.ts";
import { formatA1, type CellAt } from "@agentic-office/types";
import { textOf } from "./book-parts.ts";
import { sheetsNow, type BookRead } from "./book-things.ts";
import { cut, type Finding } from "./things.ts";

/** Tahoma 9 as Excel draws a note, in pixels: a character over English words, a line, and the margins of both sides. */
const [CHAR, LINE, PAD] = [6, 14, 8];
/** How much more than the box its words take before it is said: programs break lines each in its own way. */
const SPARE = 1.25;
/** The box a fix gives as wide as this, where the old one is not known. */
const WIDE = 300;

interface Box {
  readonly width: number;
  readonly height: number;
}
const PIXELS: Readonly<Record<string, number>> = { px: 1, pt: 4 / 3, in: 96, cm: 96 / 2.54, mm: 96 / 25.4 };
function sizeIn(body: string, side: "width" | "height"): number | null {
  const m = new RegExp(`style\\s*=\\s*["'][^"']*(?<![\\w-])${side}\\s*:\\s*([\\d.]+)(px|pt|in|cm|mm)`, "u").exec(body);
  return m === null ? null : Number(m[1]) * (PIXELS[m[2] ?? ""] ?? 1);
}

/** The box of each note of a sheet, by its cell. */
function boxesOf({ doc }: BookRead, sheet: SheetModel): Map<string, Box> {
  const out = new Map<string, Box>();
  for (const { type, part } of sheet.part === null ? [] : relationshipsOf(doc, sheet.part)) {
    for (const shape of type.endsWith("/vmlDrawing") ? noteShapes(textOf(doc, part)) : []) {
      const [row, col] = [boxField(shape, "Row"), boxField(shape, "Column")];
      const [width, height] = [sizeIn(shape.body, "width"), sizeIn(shape.body, "height")];
      if (row !== null && col !== null && width !== null && height !== null) out.set(`${Number(row.value) + 1},${Number(col.value) + 1}`, { width, height });
    }
  }
  return out;
}

const heightFor = (text: string, width: number): number => {
  const chars = Math.max(6, (width - PAD) / CHAR);
  return text.split("\n").reduce((n, l) => n + Math.max(1, Math.ceil(l.length / chars)), 0) * LINE + PAD;
};
const cutsOff = (text: string, { width, height }: Box): boolean => heightFor(text, width) > height * SPARE;
const keyOf = ({ at }: Note): string => `${at.row},${at.col}`;

interface Short {
  readonly note: Note;
  readonly box: Box;
  /** The box it had, where it held the words; null for a note of no old file. */
  readonly had: Box | null;
}

/** The note a threaded comment leaves for programs that do not know threads. Excel shows the thread in its place. */
const OF_THREAD = /^\[Threaded comment\]/u;

/** The notes that their boxes cut off now, new ones and those whose box held them before. `cellsOn` says cells as a person does. */
export function noteBoxes(was: BookRead | null, now: BookRead, cellsOn: (sheet: string, cells: readonly CellAt[]) => string): Finding[] {
  const olds = new Map(was === null ? [] : [...sheetsNow(was.model, now.model)].map(([a, b]) => [b, a] as const));
  return now.model.sheets.flatMap((sheet): Finding[] => {
    const notes = sheet.notes.filter((n) => !n.threaded && n.text.trim() !== "" && !OF_THREAD.test(n.text));
    if (notes.length === 0) return [];
    const [old, boxes] = [olds.get(sheet), boxesOf(now, sheet)];
    const hadBoxes = old === undefined || was === null ? new Map<string, Box>() : boxesOf(was, old);
    const before = new Map((old?.notes ?? []).map((n) => [n.text.trim(), hadBoxes.get(keyOf(n)) ?? null] as const));
    const short = notes.flatMap((note): Short[] => {
      const box = boxes.get(keyOf(note));
      if (box === undefined || !cutsOff(note.text, box)) return [];
      const had = before.get(note.text.trim());
      if (had === undefined) return [{ note, box, had: null }];
      return had === null || cutsOff(note.text, had) ? [] : [{ note, box, had }];
    });
    const [first] = short;
    if (first === undefined) return [];
    const one = short.length === 1;
    const { note, box, had } = first;
    const [w, h] = [Math.round(box.width), Math.round(box.height)];
    const want = had === null ? { width: WIDE, height: Math.ceil(heightFor(note.text, WIDE) / 10) * 10 + 10 } : { width: Math.round(had.width), height: Math.round(had.height) };
    const a1 = formatA1({ top: note.at.row, bottom: note.at.row, left: note.at.col, right: note.at.col }, null);
    return [
      {
        ...{ key: `note boxes ${sheet.name} ${short.map((s) => cut(s.note.text, 30)).join("|")}`, at: cellsOn(sheet.name, short.map((s) => s.note.at)), rank: 2 as const },
        seen: `the ${one ? "note shows" : "notes show"} in ${one ? "a box" : "boxes"} of ${w} by ${h} pixels, which ${one ? "ends before its words do" : "end before their words do"}${had === null ? "" : `, where ${one ? "it" : `${a1}'s`} had ${want.width} by ${want.height}`}`,
        fix: `Give ${one ? "it" : "each"} a box that holds ${one ? "it" : "its note"} before the save (openpyxl${one ? "" : `, for ${a1}`}: comment.width, comment.height = ${want.width}, ${want.height})${had === null ? "" : ", as openpyxl reads no note's box"}`,
      },
    ];
  });
}
