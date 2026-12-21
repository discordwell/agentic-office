// Table rows a copy inserts or deletes. A row a copy deletes (its trPr's w:del) gets the same mark in the file, under
// the copy's author and date; the words in its cells are its paragraphs' changes. A row a copy inserts is written whole
// after the file's row the copy's row before it pairs with, with new ids, its bookmarks left out.
// The same row inserted or deleted by two copies is written once. A row that names a part (a picture, a link) is not
// carried, and is named.
import { children, type Named } from "../wml/names.ts";
import { elementRange, escapeAttribute, type XmlSplice } from "../xml/index.ts";
import { atomsOf, isDeletion, type Rev } from "./atoms.ts";
import type { Body, Unit } from "./blocks.ts";
import type { Left } from "./report.ts";

const removes = (r: Rev | null): boolean =>
  r !== null && (r.kind === "del" || r.kind === "moveFrom");
const esc = (s: string): string => escapeAttribute(s, '"');
const RELATED = /\sr:(?:id|embed|link|pict|dm|lo|qs|cs)\s*=|<w:(?:foot|end)noteReference\b/u;

/** A row's words as Accept All leaves them, its cells' paragraphs in order. */
export function rowText(n: Named, tr: number): string {
  const out: string[] = [];
  const walk = (el: number): void => {
    for (const c of children(n, el)) {
      if (n.name[c] === "w:p")
        out.push(
          atomsOf(n, c, "row")
            .filter((a) => !a.chain.some(isDeletion))
            .map((a) => (a.k === "char" ? (a.code ? "" : a.ch) : a.k === "item" ? a.key : ""))
            .join(""),
        );
      else walk(c);
    }
  };
  walk(tr);
  return out.join("|");
}

/** The rows inserted after a unit: a row's, or for a table those before its first row. */
const addedTexts = (b: Body, u: Unit): string[] => u.added.map((tr) => rowText(b.n, tr));

/** Whether the copy's row and the file's agree as Accept All leaves them: deleted or not, and the rows after each. */
export function rowsAgree(mine: Body, m: Unit, copy: Body, c: Unit): boolean {
  return (
    removes(m.rowMark) === removes(c.rowMark) &&
    addedTexts(mine, m).join("\n") === addedTexts(copy, c).join("\n")
  );
}

/** A copy's comment mark as the file holds it, by its comment's id in the copy; null when it is not brought. */
export type RowMark = (id: string, kind: "start" | "end" | "ref", xml: string) => string | null;

const idIn = (xml: string): string => /\sw:id=(["'])([^"']*)\1/u.exec(xml)?.[2] ?? "";

/** A copy's row written into the file: new revision ids, its brought comments' marks, no bookmarks or paraIds. */
function rowXml(copy: Body, tr: number, id: () => number, mark: RowMark): string {
  const r = elementRange(copy.n.t, tr);
  return copy.n.t.source
    .slice(r.from, r.to)
    .replace(/<w:bookmark(?:Start|End)\b[^>]*\/>/gu, "")
    .replace(/<w:commentRange(Start|End)\b[^>]*\/>/gu, (xml, side: string) =>
      mark(idIn(xml), side === "Start" ? "start" : "end", xml) ?? "",
    )
    .replace(
      /(<w:r\b[^>]*>(?:(?!<\/w:r>)[\s\S])*?)(<w:commentReference\b[^>]*\/>)((?:(?!<\/w:r>)[\s\S])*?<\/w:r>)/gu,
      (_m, before: string, xml: string, after: string) => {
        const ref = mark(idIn(xml), "ref", xml);
        return ref === null ? "" : `${before}${ref}${after}`;
      },
    )
    .replace(/\sw14:(?:paraId|textId)=(["'])[^"']*\1/gu, "")
    .replace(
      /(<w:(?:ins|del|moveFrom|moveTo)\b[^>]*?\sw:id=)(["'])[^"']*\2/gu,
      (_m, pre: string) => `${pre}"${id()}"`,
    );
}

/** The file's row with its deletion marked in its trPr. */
function deletedRow(file: Body, tr: number, rev: Rev, id: number): XmlSplice {
  const n = file.n;
  const del = `<w:del w:id="${id}" w:author="${esc(rev.author)}" w:date="${esc(rev.date)}"/>`;
  const trPr = children(n, tr).find((c) => n.name[c] === "w:trPr");
  if (trPr === undefined) {
    const before = children(n, tr).find((c) => n.name[c] !== "w:tblPrEx");
    const at =
      before === undefined ? elementRange(n.t, tr).to - `</w:tr>`.length : (n.t.start[before] ?? 0);
    return { from: at, to: at, text: `<w:trPr>${del}</w:trPr>` };
  }
  const r = elementRange(n.t, trPr);
  const text = n.t.source.slice(r.from, r.to);
  const own = text.endsWith("/>")
    ? `${text.replace(/\s*\/>$/u, ">")}${del}</w:trPr>`
    : text.replace(/(<w:trPrChange\b|<\/w:trPr>)/u, `${del}$1`);
  return { from: r.from, to: r.to, text: own };
}

/** A row change written: its key (copy, unit, and the copy's row for an insertion), whose it is, and its words. */
export interface RowDone {
  readonly key: string;
  readonly copy: number;
  readonly unit: number;
  readonly author: string;
  readonly text: string;
  readonly deleted: boolean;
}

export interface RowWork {
  readonly splices: XmlSplice[];
  readonly left: Left[];
  /** "copy:unit" of each row a line names for that copy. */
  readonly excused: string[];
  readonly done: RowDone[];
}

/**
 * The rows the copies insert and delete, written once each, but those whose key `skip` holds and those whose words
 * `asked` does not take (ao bring --only), which no line names. `id`: a new revision id for a copy's element; `mark`:
 * a mark of a copy's comment inside a new row.
 */
export function rowWork(
  file: Body,
  copies: readonly Body[],
  pairs: readonly ReadonlyMap<number, number>[],
  id: (copy: number) => number,
  skip: ReadonlySet<string>,
  asked: (text: string) => boolean,
  mark: (copy: number) => RowMark,
): RowWork {
  const splices: XmlSplice[] = [];
  const left: Left[] = [];
  const excused: string[] = [];
  const done: RowDone[] = [];
  const deleted = new Set<number>();
  const inserted = new Map<number, Set<string>>();
  copies.forEach((copy, k) => {
    for (const u of file.units) {
      const c = copy.units[pairs[k]?.get(u.index) ?? -1];
      if (c === undefined || c.cls !== u.cls || (u.cls !== "row" && u.cls !== "table")) continue;
      const del = `${k}:${u.index}:del`;
      const deletes = u.cls === "row" && removes(c.rowMark) && u.rowMark === null;
      if (deletes && !asked(u.text)) excused.push(`${k}:${u.index}`);
      else if (deletes && !skip.has(del)) {
        const rev = c.rowMark as Rev;
        if (deleted.has(u.index)) {
          left.push({ k: "row", copy: k, author: rev.author, text: u.text, why: "same" });
          excused.push(`${k}:${u.index}`);
        } else {
          deleted.add(u.index);
          splices.push(deletedRow(file, u.el, rev, id(k)));
          const by = { copy: k, unit: u.index, author: rev.author, text: u.text, deleted: true };
          done.push({ key: del, ...by });
        }
      }
      const own = new Set(addedTexts(file, u));
      const seen = inserted.get(u.index) ?? new Set<string>();
      inserted.set(u.index, seen);
      const last = u.added.at(-1) ?? (u.cls === "row" ? u.el : null);
      const n = file.n;
      const firstRow = children(n, u.el).find((x) => n.name[x] === "w:tr");
      const at = last !== null ? elementRange(n.t, last).to : (n.t.start[firstRow ?? u.el] ?? 0);
      for (const tr of c.added) {
        const text = rowText(copy.n, tr);
        const key = `${k}:${u.index}:${tr}`;
        if (own.has(text) || skip.has(key)) continue;
        if (!asked(text)) {
          excused.push(`${k}:${u.index}`);
          continue;
        }
        const author =
          /w:author="([^"]*)"/u.exec(copy.n.t.source.slice(elementRange(copy.n.t, tr).from))?.[1] ??
          "";
        const r = elementRange(copy.n.t, tr);
        if (RELATED.test(copy.n.t.source.slice(r.from, r.to))) {
          left.push({ k: "row", copy: k, author, text, why: "unsupported" });
          excused.push(`${k}:${u.index}`);
        } else if (seen.has(text)) {
          left.push({ k: "row", copy: k, author, text, why: "same" });
          excused.push(`${k}:${u.index}`);
        } else {
          seen.add(text);
          splices.push({ from: at, to: at, text: rowXml(copy, tr, () => id(k), mark(k)) });
          done.push({ key, copy: k, unit: u.index, author, text, deleted: false });
        }
      }
    }
  });
  return { splices, left, excused, done };
}
