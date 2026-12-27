// Whose name a comment or a note carries: one that still names who wrote it and says something else than they wrote, new
// ones under a name that nobody chose, as a library puts it there, or under what each is about, and a person's that a
// program took the name off.
import { cut, listed, pageName, reworded, signedKey, some, spokenTo, unnamed, unsigned, unsignedKey, wordRead, type Finding, type Signed } from "@agentic-office/service/ao/check";
import { formatA1 } from "@agentic-office/types";
import type { BookLook, PdfLook, WordLook } from "./parts.ts";

const plain = (t: string): string => t.replace(/\s+/gu, " ").trim();

/** How a format speaks of its notes: `nobody`: names that are nobody's in it beside those of libraries; ao's own there
 *  are none of them: "Author" in a Word file, no name in a workbook. `sign`: what writes a name. */
interface Kind {
  readonly what: string;
  readonly nobody: readonly string[];
  readonly sign: (name: string) => string;
  /** Where several of them stand, in one text. */
  readonly where: (of: readonly Signed[]) => string;
}
const first = (of: readonly Signed[]): string => `${of[0]?.at ?? ""}${of.length > 1 ? ` and ${of.length - 1} more` : ""}`;
/** Each sheet with its own, as "and 3 more" after one sheet's cell reads as if all stood on that sheet. */
const onSheets = (of: readonly Signed[]): string =>
  [...Map.groupBy(of, ({ at }) => at.slice(0, at.lastIndexOf(", "))).values()].map(first).join("; ");

const WORD: Kind = { what: "comment", nobody: [""], where: first, sign: (n) => `python-docx: comment.author = "${n}", comment.initials = "…"` };
/** What PyMuPDF starts the /NM of each note it makes with; it names no author of its own accord. */
const PYMUPDF = "fitz-";
const PDF: Kind = { what: "note", nobody: ["", "author"], where: first, sign: (n) => `PyMuPDF: annot.set_info(title="${n}"), annot.update()` };

const OFFICE = "Unknown Author";
/** A name set before LibreOffice saves the workbook is gone after it, and openpyxl writes formulas without their values. */
const inBook = (hasFormulas: boolean): Kind => ({
  what: "note",
  nobody: ["author"],
  where: onSheets,
  sign: (n) => `openpyxl: cell.comment.author = "${n}", after the last save by LibreOffice, which takes every note's name off${hasFormulas ? "; then ao check on the file with --values, as openpyxl keeps no formula's value" : ""}`,
});

/** New ones signed each with what it is about, "7.3 Cap on Fees" and "Schedule B, Year 4": from so many on that differ in more than their figure, which all have. */
const TITLES = 3;
function titled(was: readonly Signed[], now: readonly Signed[], { what, where, sign }: Kind): Finding[] {
  const [names, words] = [new Set(was.map((s) => s.author)), new Set(was.map((s) => s.words))];
  const fresh = now.filter((s) => !names.has(s.author) && !words.has(s.words));
  const titles = [...new Set(fresh.map((s) => s.author))];
  if (new Set(titles.map((t) => t.replace(/\d+/gu, ""))).size < TITLES || !titles.every((t) => /\d/u.test(t))) return [];
  return [{
    key: `signed by titles ${titles.join("|")}`,
    at: where(fresh),
    seen: `${fresh.length} new ${what}s are signed ${some(titles.map((t) => `"${cut(t, 40)}"`))}, which are no names, so nobody can tell whose they are`,
    fix: `Sign them with your own name, or the one the request asks for (${sign("…")}), and leave what each is about to its words`,
    rank: 2,
  }];
}

function found(was: readonly Signed[], now: readonly Signed[], kind: Kind): Finding[] {
  const { what, nobody, sign, where } = kind;
  const lost = unnamed(was, now);
  const names = [...new Set(lost.map((l) => l.from.author))];
  const one = lost.length === 1;
  return [
    ...titled(was, now, kind),
    ...reworded(was, now).map(
      ({ from, to }): Finding => ({
        key: signedKey(from.words),
        at: to.at,
        seen: `the ${what} there is signed ${to.author} and no longer says what they wrote, "${cut(from.words, 80)}"`,
        fix: `Leave their words as they were and put yours in a ${what} of your own, unless the request asks to reword theirs`,
        rank: 1,
      }),
    ),
    ...spokenTo(was, now).map(
      ({ note, to }): Finding => ({
        key: `speaks to ${note.words}`,
        at: note.at,
        seen: `${note.at.includes(cut(note.words, 40)) ? "it" : `the ${what} "${cut(note.words, 60)}"`}${note.author === "" ? "" : ` by ${note.author}`} speaks to ${to}, whose own ${what}s are all out of the file`,
        fix: `Take it out as well if whoever gets the file is not to read theirs, or say in your reply that it stays`,
        rank: 1,
      }),
    ),
    ...(lost.length === 0
      ? []
      : [
          {
            key: `names off ${names.join(", ")}`,
            at: where(lost.map((l) => l.to)),
            seen: `${one ? `a ${what} that ${names[0] ?? ""} wrote no longer says so` : `${lost.length} ${what}s no longer say who wrote them, ${listed(names)}`}${lost.some((l) => l.to.author === OFFICE) ? `: ${one ? "it is" : "they are"} signed "${OFFICE}" now` : ""}`,
            fix: `Put ${one ? "the name" : "each name"} back (${sign(names[0] ?? "")}), unless the request asks to take names out`,
            rank: 2,
          } as const,
        ]),
    ...[...unsigned(was, now, nobody)].map(([author, of]): Finding => {
      const several = of.length > 1;
      return {
        key: unsignedKey(author),
        at: where(of),
        seen: `${of.length} new ${what}${several ? "s" : ""} ${author === "" ? `carr${several ? "y" : "ies"} no name, so nobody can tell whose ${several ? "they are" : "it is"}` : `${several ? "are" : "is"} signed "${author}", a name that a program fills in`}`,
        fix: `Sign ${several ? "them" : "it"} with your own name, or the one the request asks for${lost.length > 0 ? ", in the same way" : ` (${sign("…")})`}`,
        rank: 3,
      };
    }),
  ];
}

export function wordsSigned({ was, now }: WordLook): Finding[] {
  if (was === null) return [];
  const of = (doc: WordLook["now"]): Signed[] =>
    [...wordRead(doc).view.wdoc.comments.values()].map((c) => {
      const words = plain(c.blocks.map((b) => b.pieces.map((p) => (p.k === "text" ? p.text : " ")).join("")).join(" "));
      return { author: plain(c.author), words, at: `the comment "${cut(words, 40)}"`, date: c.date };
    });
  return found(of(was), of(now), WORD);
}

export function notesSigned({ was, now }: BookLook): Finding[] {
  if (was === null) return [];
  // A comment people answer that a program kept as Excel's note for older programs is theirs still, behind Excel's own words.
  const answered = was.model.sheets.flatMap((s) => s.notes.filter((n) => n.threaded && plain(n.text) !== "").map((n) => plain(n.text)));
  const wordsOf = (text: string): string => (text.startsWith("[") ? (answered.find((w) => text.endsWith(` ${w}`)) ?? text) : text);
  const of = ({ model }: BookLook["now"]): Signed[] =>
    model.sheets.flatMap((s) =>
      s.notes.map((n) => ({ author: plain(n.author), words: wordsOf(plain(n.text)), at: `sheet "${s.name}", ${formatA1({ top: n.at.row, bottom: n.at.row, left: n.at.col, right: n.at.col }, null)}` })),
    );
  const hasFormulas = now.model.sheets.some((s) => s.cells.rowNumbers().some((r) => s.cells.row(r).some((c) => c.formula !== null)));
  return found(of(was), of(now), inBook(hasFormulas));
}

export function pagesSigned({ was, now }: PdfLook): Finding[] {
  if (was === null) return [];
  const of = ({ model }: PdfLook["now"]): Signed[] =>
    model.notes.flatMap((n) => {
      const page = model.pages.find((p) => p.key === n.page);
      return page === undefined ? [] : [{ author: plain(n.author ?? ""), words: plain(n.text ?? ""), at: pageName(model, page), isBare: n.kind === "free_text" || !(n.nm ?? "").startsWith(PYMUPDF) }];
    });
  return found(of(was), of(now), PDF);
}
