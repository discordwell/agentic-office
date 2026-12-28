// The notes and threaded comments holders: on the changed sheet each note's ref in the comments part, the VML shape
// that draws it (x:Row and x:Column of its cell, and the x:Anchor box), and each threaded comment's ref move with their
// cells. A note whose cell a delete takes goes with it, its shape and its thread too, and the receipt lists the note
// and the thread, as Excel removes a note with its cell. VML is read and spliced as text: it need not be well formed.
// x:Row, x:Column and x:Anchor count from 0.
import { quoteSheet } from "@agentic-office/types";
import type { XmlSplice } from "../../xml/index.ts";
import { formulaUnparsed } from "../refusals.ts";
import { areaOfText, areaText, attrAt, attrSplice, removal, tokensOf } from "../sheet-xml.ts";
import { keptLine, shiftArea, shiftLine } from "../span.ts";
import {
  EditsBuilder,
  type HolderBook,
  type HolderChange,
  type HolderResult,
  type ReferenceHolder,
} from "../types.ts";
import { boxField, noteShapes, type NoteShape } from "./note-shapes.ts";
import { descendantsNamed, keptOn, partSource } from "./xml.ts";

const flat = (c: HolderChange): HolderChange => ({ ...c, grow: null });

/** Each element's ref moved with its cell, or removed with it; the ref that reads as none, if any. */
function refs(
  book: HolderBook,
  c: HolderChange,
  tag: "comment" | "threadedComment",
  out: EditsBuilder,
): string | null {
  const sheet = book.model.sheets.find((s) => s.key === c.sheet);
  const what = tag === "comment" ? "note" : "threaded comment";
  const kind = tag === "comment" ? "comments" : "threaded_comments";
  for (const p of keptOn(book.model, c.sheet, [kind])) {
    const t = tokensOf(book.doc, p.part);
    for (const el of descendantsNamed(t, tag)) {
      const ref = attrAt(t, el, "ref");
      if (ref === null) continue;
      const was = `${what} ${quoteSheet(sheet?.name ?? "")}!${ref.value}`;
      const area = areaOfText(ref.value);
      if (area === null) return was;
      const next = shiftArea(area, flat(c));
      if (next === null) {
        out.splice(p.part, removal(t, el));
        // A thread's replies share its ref: the receipt names the thread once.
        if (!out.removed.includes(was)) out.removed.push(was);
        continue;
      }
      const text = areaText(next);
      if (text !== ref.value) out.splice(p.part, attrSplice(t, el, "ref", text));
    }
  }
  return null;
}

/** A 0-based line through the change; null when a delete takes it. */
const zeroLine = (n: number, c: HolderChange): number | null => {
  const l = shiftLine(n + 1, c);
  return l === null ? null : l - 1;
};

/**
 * x:Anchor's four corners, "col, off, row, off" twice, each line moved; a deleted corner's offset goes to 0. Null where
 * none moves, so that the text stays as it is written.
 */
function anchorText(text: string, c: HolderChange): string | null {
  const v = text.split(",").map((s) => Number(s.trim()));
  if (v.length !== 8 || v.some((n) => !Number.isInteger(n))) return null;
  const out = [...v];
  for (const at of [0, 4]) {
    const [col, row] = [at, at + 2];
    const line = c.axis === "col" ? col : row;
    const n = v[line] ?? 0;
    const moved = zeroLine(n, c);
    out[line] = moved ?? keptLine(n + 1, c) - 1;
    if (moved === null) out[line + 1] = 0;
  }
  return out.every((n, i) => n === v[i]) ? null : out.join(", ");
}

/** One note shape's splices, or "gone" when a delete takes its cell. */
function shapeSplices(shape: NoteShape, c: HolderChange): XmlSplice[] | "gone" {
  const out: XmlSplice[] = [];
  const col = Number(boxField(shape, "Column")?.value.trim()) + 1;
  if (c.moves?.(col, col) === false) return out;
  const line = boxField(shape, c.axis === "row" ? "Row" : "Column");
  if (line !== null) {
    const n = zeroLine(Number(line.value.trim()), c);
    if (n === null) return "gone";
    if (String(n) !== line.value) out.push({ from: line.from, to: line.to, text: String(n) });
  }
  const box = boxField(shape, "Anchor");
  const text = box === null ? null : anchorText(box.value, c);
  if (box !== null && text !== null) out.push({ from: box.from, to: box.to, text });
  return out;
}

/** The VML parts that draw the sheet's notes, each shape moved or removed with its note's cell. */
function vml(book: HolderBook, c: HolderChange, out: EditsBuilder): void {
  for (const p of keptOn(book.model, c.sheet, ["vml"])) {
    const splices = noteShapes(partSource(book.doc, p.part)).flatMap((shape): XmlSplice[] => {
      const r = shapeSplices(shape, c);
      return r === "gone" ? [{ from: shape.from, to: shape.to, text: "" }] : r;
    });
    out.spliceAll(p.part, splices);
  }
}

export const notesHolder: ReferenceHolder = {
  kind: "notes",
  ops: ["shift"],
  rewrite(book: HolderBook, c: HolderChange): HolderResult {
    const out = new EditsBuilder();
    const unread = refs(book, c, "comment", out);
    if (unread !== null) return { refused: formulaUnparsed(c, [unread]) };
    vml(book, c, out);
    return out.done();
  },
};

export const threadedHolder: ReferenceHolder = {
  kind: "threaded_comments",
  ops: ["shift"],
  rewrite(book: HolderBook, c: HolderChange): HolderResult {
    const out = new EditsBuilder();
    const unread = refs(book, c, "threadedComment", out);
    return unread === null ? out.done() : { refused: formulaUnparsed(c, [unread]) };
  },
};
