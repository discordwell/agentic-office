// The marks a merge writes of its own: a left-out change's comment range and reference, and a paragraph mark's
// deletion or move away in its properties.
import type { CommentLook } from "../comments/look.ts";
import { escapeAttribute } from "../xml/index.ts";
import type { Atom, Rev } from "./atoms.ts";
import type { Noted } from "./clash.ts";
import type { NoteMarks } from "./merge.ts";

const esc = (s: string): string => escapeAttribute(s, '"');

/** A left-out change's comment marks: its start at `at.from`, its end and reference at `at.to`, as ao writes them. */
export function noteMarks(id: string, at: Pick<Noted, "from" | "to">, look: CommentLook): NoteMarks {
  const mark = (kind: "start" | "end", el: string): Atom => ({
    k: "mark",
    kind,
    id,
    xml: `<w:${el} w:id="${id}"/>`,
    run: null,
    chain: [],
  });
  const rPr = look.ref === null ? "" : `<w:rPr><w:rStyle w:val="${esc(look.ref)}"/></w:rPr>`;
  return {
    id,
    from: at.from,
    to: at.to,
    start: mark("start", "commentRangeStart"),
    end: [
      mark("end", "commentRangeEnd"),
      {
        k: "mark",
        kind: "ref",
        id,
        xml: `<w:commentReference w:id="${id}"/>`,
        run: { key: `note:${id}`, open: "<w:r>", rPr },
        chain: [],
      },
    ],
  };
}

/** The paragraph's properties with its mark deleted or moved away by `rev`, under `id`. */
export function withRemovedMark(pPr: string, rev: Rev, id: number): string {
  const el = rev.kind === "moveFrom" ? "w:moveFrom" : "w:del";
  const del = `<${el} w:id="${id}" w:author="${esc(rev.author)}" w:date="${esc(rev.date)}"/>`;
  if (pPr === "" || /^<w:pPr\s*\/>$/u.test(pPr)) return `<w:pPr><w:rPr>${del}</w:rPr></w:pPr>`;
  const rPr = /<w:rPr(?=[\s>/])[^>]*?(\/?)>/u.exec(pPr);
  if (rPr !== null) {
    const at = rPr.index + rPr[0].length;
    return rPr[1] === "/"
      ? `${pPr.slice(0, rPr.index)}<w:rPr>${del}</w:rPr>${pPr.slice(at)}`
      : `${pPr.slice(0, at)}${del}${pPr.slice(at)}`;
  }
  const end = /<w:sectPr\b|<w:pPrChange\b|<\/w:pPr>/u.exec(pPr);
  const at = end?.index ?? pPr.length;
  return `${pPr.slice(0, at)}<w:rPr>${del}</w:rPr>${pPr.slice(at)}`;
}
