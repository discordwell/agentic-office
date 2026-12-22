// Notes put into a PDF whose own ones are another's: one that stands right on another, whose sign then hides that one's,
// and those with no date where each of the file's own has one, as a script leaves them that brings them over from a copy.
import { cut, listed, pageName, type Finding, type PdfRead } from "@agentic-office/service/ao/check";
import type { PdfLook } from "./parts.ts";

type Note = PdfRead["model"]["notes"][number];

/** Points two signs may stand apart and still look like one. */
const NEAR = 3;

/** The kinds that are drawn as a sign of one size beside what they speak of. */
const isSign = (n: Note): boolean => n.kind === "note" && !n.hidden && n.replyTo === null;
const over = (a: Note, b: Note): boolean =>
  a.page === b.page && Math.abs(a.rect.x0 - b.rect.x0) <= NEAR && Math.abs(a.rect.top - b.rect.top) <= NEAR;
const said = (n: Note): string => `the note "${cut(n.text ?? "", 48)}"${n.author === null ? "" : ` of ${n.author}`}`;

export function notesMet({ was, now }: PdfLook): Finding[] {
  if (was === null) return [];
  const { model } = now;
  const had = new Set(was.model.notes.map((n) => `${n.author ?? ""} ${n.text ?? ""}`));
  const isNew = (n: Note): boolean => !had.has(`${n.author ?? ""} ${n.text ?? ""}`);
  const signs = model.notes.filter(isSign);
  const page = (n: Note): string => {
    const at = model.pages.find((p) => p.key === n.page);
    return at === undefined ? "the file" : pageName(model, at);
  };
  const met = signs.flatMap((n, k): Finding[] => {
    const under = isNew(n) ? signs.find((o, j) => j !== k && over(n, o) && (!isNew(o) || j < k)) : undefined;
    if (under === undefined) return [];
    return [{ key: `note on note ${n.text ?? ""}`, at: page(n), seen: `${said(n)} stands right on ${said(under)}, so the page shows one sign for the two`, fix: "Move it beside the other", rank: 2 }];
  });
  const own = was.model.notes.filter((n) => n.kind !== "link" && n.text !== null);
  const undated = model.notes.filter((n) => isNew(n) && n.kind !== "link" && n.author !== null && (n.text ?? "") !== "" && n.modified === null);
  if (undated.length === 0 || own.length === 0 || own.some((n) => n.modified === null)) return met;
  const pages = [...new Set(undated.map(page))].map((p) => p.replace("page ", ""));
  const [first] = undated;
  const which = undated.length === 1 && first !== undefined ? said(first) : `${undated.length} of its new notes, on page${pages.length === 1 ? "" : "s"} ${listed(pages)},`;
  return [
    ...met,
    {
      key: `undated notes ${undated.map((n) => n.text ?? "").join("|")}`,
      at: "the file",
      seen: `${which} ${undated.length === 1 ? "has" : "have"} no date, where the notes it had all have one`,
      fix: "Set /M to when each was written: for one out of another file, its date there",
      rank: 3,
    },
  ];
}
