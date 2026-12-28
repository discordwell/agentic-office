// A workbook made ready to send: what does not show goes where nothing that shows is another one without it, then the
// comments, what its own stores keep of words that no cell holds, and the names and places of those who made it.
import type { OpenDocument } from "@agentic-office/contracts";
import { authored, DEFAULT_LIMITS, decodeAttribute, elementRange, mainDocumentPart, openPackage, packageParts, partBytes, relationshipsOf, savePackage, type PartEdit } from "@agentic-office/service/core";
import { noteShapes } from "@agentic-office/service/core/refs";
import type { PartName } from "@agentic-office/types";
import { addressOf } from "../book/address.ts";
import { changeBook } from "../book/change.ts";
import { bookIn } from "../book/open.ts";
import type { BookChange } from "../book/types.ts";
import { pivotCopies, stringsLeft } from "../check/book.ts";
import type { Held } from "../check/types.ts";
import { namesBare, planned, replaced, withoutStrays, type Asked, type Cleaned } from "./copy-office.ts";

type Hidden = Extract<Held, { kind: "hidden" }>;

/** Formulas that give another value each time they are worked out. */
const MOVING = /\b(?:NOW|TODAY|RAND|RANDBETWEEN|RANDARRAY|OFFSET|INDIRECT|CELL|INFO)\(/iu;
/** Whether every cell that is left shows what it did. */
const isSeenAlike = (changes: readonly BookChange[]): boolean =>
  changes.every((c) => c.kind === "removed" || (c.kind !== "format" && c.empty === undefined && c.held.length === c.holds.length && c.held.every((h, k) => h.shown === c.holds[k]?.shown || MOVING.test(h.formula ?? ""))));

/** The file without these, last first, but for those that something that shows is worked out from: these go into `stay`. */
async function withoutHidden(file: Uint8Array, hidden: readonly Hidden[], asked: Asked, stay: Set<Held>): Promise<Uint8Array> {
  const [first] = hidden;
  if (first === undefined) return file;
  const r = await changeBook(file, hidden.map((h) => ({ remove: h.lines[0] ?? "" })), { author: asked.author ?? "ao", now: asked.now });
  if (r.ok && isSeenAlike(r.changes)) return r.file;
  if (hidden.length === 1) {
    stay.add(first);
    return file;
  }
  const half = hidden.length >> 1;
  return withoutHidden(await withoutHidden(file, hidden.slice(0, half), asked, stay), hidden.slice(half), asked, stay);
}

/** Whether it stands on a sheet that its owner protected, where nothing is taken out. */
function locked(file: Uint8Array): (h: Hidden) => boolean {
  const opened = bookIn(file);
  const sheets = opened.ok ? opened.book.model.sheets.filter((s) => s.protected).map((s) => s.name) : [];
  return ({ cells, lines }) => cells !== undefined && sheets.some((s) => lines[0] === addressOf(s, cells));
}

const RANK: Readonly<Partial<Record<Hidden["what"], number>>> = { rows: 0, columns: 1, sheet: 2 };
/** From the last row up, so that what goes moves nothing that goes after it. */
const lastFirst = (hidden: readonly Hidden[]): Hidden[] => hidden.toReversed().toSorted((a, b) => (RANK[a.what] ?? 3) - (RANK[b.what] ?? 3));

/** The notes and comments of every sheet, with the boxes they are drawn in, and the list of who wrote them. */
function withoutComments(doc: OpenDocument): OpenDocument {
  const boxes: PartEdit[] = [];
  const bare = planned(doc, (p) => {
    const main = mainDocumentPart(doc);
    for (const r of relationshipsOf(doc, main)) if (/\/person$/u.test(r.type)) p.unrelate(main, r.id);
    for (const { name } of packageParts(doc)) {
      const all = name.endsWith(".rels") ? [] : relationshipsOf(doc, name);
      if (!all.some((r) => /\/(?:comments|threadedComment)$/u.test(r.type))) continue;
      for (const r of all) {
        if (/\/(?:comments|threadedComment)$/u.test(r.type)) p.unrelate(name, r.id);
        if (r.part === null || !r.type.endsWith("/vmlDrawing")) continue;
        const read = partBytes(doc, r.part);
        const text = read?.ok === true ? new TextDecoder().decode(read.bytes) : "";
        const notes = noteShapes(text);
        const left = notes.reduceRight((t, s) => t.slice(0, s.from) + t.slice(s.to), text);
        const t = p.tokens(name);
        const el = Array.from({ length: t.count }, (_, i) => i).find((i) => t.source.startsWith("<legacyDrawing ", t.start[i] ?? 0) && t.source.slice(t.start[i], elementRange(t, i).to).includes(`"${r.id}"`));
        if (/<(?:\w+:)?(?:shape|rect|oval|group|line|roundrect)\b/u.test(left) || el === undefined) boxes.push({ part: r.part, text: left });
        else {
          p.splice(name, { ...elementRange(t, el), text: "" });
          p.unrelate(name, r.id);
        }
      }
    }
  });
  return replaced(bare, boxes);
}

/** The words that no cell holds, out of the list of strings and the copies of pivot tables, whose places stay as they are found by their number. */
function storesBare(file: OpenDocument): OpenDocument {
  const strings = stringsLeft(file);
  const list = strings[0]?.part;
  const bare = list === undefined ? file : replaced(file, [{ part: list, text: strings.reduceRight((t, s) => `${t.slice(0, s.from)}<si><t></t></si>${t.slice(s.to)}`, textOf(file, list)) }]);
  const opened = bookIn(savePackage(bare));
  if (!opened.ok) throw new Error(`the copy does not read: ${opened.refused.said}`);
  const { doc } = opened.book;
  return replaced(doc, pivotCopies(opened.book).filter((c) => !c.outside && c.words.length > 0).flatMap(({ parts, words }) => {
    const places = new Map(words.map((w, k) => [w, `(${k + 1})`] as const));
    return parts.map((part, k): PartEdit => {
      const text = textOf(doc, part).replace(/(<(?:\w+:)?s\b[^>]*?\bv=")([^"]*)(")/gu, (all, before: string, v: string, after: string) => {
        const place = places.get(decodeAttribute(v).trim());
        return place === undefined ? all : `${before}${place}${after}`;
      });
      // Excel counts anew as it opens the file.
      return { part, text: k > 0 || /\brefreshOnLoad="1"/u.test(text) ? text : text.replace(/<((?:\w+:)?pivotCacheDefinition)\b/u, '<$1 refreshOnLoad="1"').replace(/(refreshOnLoad="1"[^>]*?) refreshOnLoad="(?:0|false)"/u, "$1") };
    });
  }));
}
const textOf = (doc: OpenDocument, part: PartName): string => {
  const read = partBytes(doc, part);
  return read?.ok === true ? new TextDecoder().decode(read.bytes) : "";
};

/** The folder it was saved in last, which Excel keeps in the workbook's own part. */
const FOLDER = /<mc:AlternateContent\b[^>]*>\s*<mc:Choice\b[^>]*>\s*<x15ac:absPath\b[^>]*\/>\s*<\/mc:Choice>\s*<\/mc:AlternateContent>/u;

function withoutNames(doc: OpenDocument, { author, now }: Asked): OpenDocument {
  const main = mainDocumentPart(doc);
  const text = textOf(doc, main);
  return authored(namesBare(FOLDER.test(text) ? replaced(doc, [{ part: main, text: text.replace(FOLDER, "") }]) : doc), author, now);
}

export async function cleanBook(given: Uint8Array, holds: readonly Held[], asked: Asked): Promise<Cleaned> {
  const hidden = holds.filter((h) => h.kind === "hidden");
  const stay = new Set<Held>(asked.keep.has("hidden") ? hidden : hidden.filter(locked(given)));
  const opened = openPackage(await withoutHidden(given, lastFirst(hidden.filter((h) => !stay.has(h))), asked, stay), DEFAULT_LIMITS, ["spreadsheet"]);
  if (!opened.ok) throw new Error(`the copy does not read: ${opened.refusal.detail}`);
  let { doc } = opened;
  if (!asked.keep.has("comments")) doc = withoutComments(doc);
  if (asked.changes !== "keep") {
    const main = mainDocumentPart(doc);
    const own = relationshipsOf(doc, main).filter((r) => /\/(?:revisionHeaders|usernames)$/u.test(r.type));
    doc = planned(doc, (p) => own.forEach((r) => p.unrelate(main, r.id)));
  }
  if (!asked.keep.has("hidden")) doc = storesBare(doc);
  if (!asked.keep.has("names")) doc = withoutNames(doc, asked);
  const { doc: last, signed } = withoutStrays(doc);
  return { bytes: savePackage(last), signed, hidden: { went: new Set(hidden.filter((h) => !stay.has(h))), stay } };
}
