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

const FIELD = (name: string): RegExp =>
  new RegExp(`(<(?:[\\w.-]+:)?${name}>)([^<]*)(</(?:[\\w.-]+:)?${name}>)`, "u");
const SHAPE = /<((?:[\w.-]+:)?)shape\b(?:[^>"']|"[^"]*"|'[^']*')*>/gu;

/** A 0-based line through the change; null when a delete takes it. */
const zeroLine = (n: number, c: HolderChange): number | null => {
  const l = shiftLine(n + 1, c);
  return l === null ? null : l - 1;
};

/** x:Anchor's four corners, "col, off, row, off" twice, each line moved; a deleted corner's offset goes to 0. */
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
  return out.join(", ");
}

/** One note shape's splices, or "gone" when a delete takes its cell. */
function shapeSplices(body: string, from: number, c: HolderChange): XmlSplice[] | "gone" {
  if (!/ObjectType\s*=\s*["']Note["']/u.test(body)) return [];
  const out: XmlSplice[] = [];
  const field = (name: string, next: (v: string) => string | null): boolean => {
    const m = FIELD(name).exec(body);
    if (m === null) return true;
    const v = next(m[2] ?? "");
    if (v === null) return false;
    const at = from + m.index + (m[1] ?? "").length;
    if (v !== m[2]) out.push({ from: at, to: at + (m[2] ?? "").length, text: v });
    return true;
  };
  const axisField = c.axis === "row" ? "Row" : "Column";
  const kept = field(axisField, (v) => {
    const n = zeroLine(Number(v.trim()), c);
    return n === null ? null : String(n);
  });
  if (!kept) return "gone";
  field("Anchor", (v) => anchorText(v, c) ?? v);
  return out;
}

/** The VML parts that draw the sheet's notes, each shape moved or removed with its note's cell. */
function vml(book: HolderBook, c: HolderChange, out: EditsBuilder): void {
  for (const p of keptOn(book.model, c.sheet, ["vml"])) {
    const text = partSource(book.doc, p.part);
    const splices: XmlSplice[] = [];
    for (const m of text.matchAll(SHAPE)) {
      if (m[0].endsWith("/>")) continue;
      const start = m.index;
      const close = text.indexOf(`</${m[1] ?? ""}shape>`, start);
      if (close < 0) continue;
      const end = close + `</${m[1] ?? ""}shape>`.length;
      const r = shapeSplices(text.slice(start, end), start, c);
      if (r === "gone") splices.push({ from: start, to: end, text: "" });
      else splices.push(...r);
    }
    out.splice(p.part, ...splices);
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
