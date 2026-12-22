// The receipt of ao bring on a PDF: what each copy's authors brought, a line for each thing not brought and why, then
// the notes the file holds and what the bring checked, in the form of the Word receipt (ao/bring.ts). The data is the
// core's (core/pdf/bring/report.ts).
import type { NoteCount, NoteLeft, NoteSaid, NotesReport, PageDiffers } from "../../core/pdf/bring/index.ts";
import type { Brought } from "../bring.ts";

const plural = (n: number, one: string, more = `${one}s`): string => `${n} ${n === 1 ? one : more}`;
const q = (s: string, max = 60): string => {
  const t = s.replace(/\s+/gu, " ").trim();
  return `"${t.length <= max ? t : `${t.slice(0, max - 1).trimEnd()}…`}"`;
};
const listed = (xs: readonly string[]): string =>
  xs.length < 2 ? (xs[0] ?? "") : `${xs.slice(0, -1).join(", ")} and ${xs.at(-1) ?? ""}`;
const who = (author: string): string => (author === "" ? "an author with no name" : author);

/** Each kind of annotation in a reader's words, one and several. */
const KIND: Readonly<Record<string, readonly [string, string]>> = {
  Text: ["sticky note", "sticky notes"],
  FreeText: ["text box", "text boxes"],
  Highlight: ["highlight", "highlights"],
  Underline: ["underline", "underlines"],
  StrikeOut: ["strikeout", "strikeouts"],
  Squiggly: ["squiggly underline", "squiggly underlines"],
  Caret: ["insertion mark", "insertion marks"],
  Ink: ["drawing", "drawings"],
  Square: ["rectangle", "rectangles"],
  Circle: ["ellipse", "ellipses"],
  Line: ["line", "lines"],
  Polygon: ["polygon", "polygons"],
  PolyLine: ["open polygon", "open polygons"],
  Stamp: ["stamp", "stamps"],
  FileAttachment: ["attached file", "attached files"],
  Redact: ["redaction mark", "redaction marks"],
  Link: ["link", "links"],
};
const kindWord = (kind: string, n: number): string => {
  const [one, more] = KIND[kind] ?? [`${kind} annotation`, `${kind} annotations`];
  return `${n} ${n === 1 ? one : more}`;
};

const pagesWord = (pages: readonly number[]): string =>
  `${pages.length === 1 ? "page" : "pages"} ${listed(pages.map(String))}`;

function countWord(c: NoteCount): string {
  const parts = [
    ...Object.entries(c.kinds).map(([kind, n]) => kindWord(kind, n)),
    ...(c.replies === 0 ? [] : [plural(c.replies, "reply", "replies")]),
    ...(c.states === 0 ? [] : [plural(c.states, "review state")]),
  ];
  return `${who(c.author)} ${listed(parts)} on ${pagesWord(c.pages)}`;
}

/** A note left out, so that a reader finds it in its copy: its kind, author, the words it marks and its own. */
function noteWord(n: NoteSaid): string {
  const kind = (KIND[n.kind] ?? [n.kind])[0];
  const on = n.on === "" || n.kind === "Text" ? "" : ` on ${q(n.on, 40)}`;
  return `${who(n.author)}'s ${kind}${on}${n.text === "" ? "" : ` ${q(n.text)}`}`;
}

function differsWord(d: PageDiffers, file: string): string {
  switch (d.why) {
    case "none":
      return `${file} has no such page`;
    case "size":
      return `the page is ${d.copy} there and ${d.file} in ${file}`;
    case "turned":
      return `the page is turned another way in ${file}`;
    case "words":
      return `the page reads ${d.copy === "" ? "no further" : q(d.copy)} there where ${file} reads ${d.file === "" ? "no further" : q(d.file)}`;
    case "moved":
      return `the page has its words in other places in ${file}`;
    case "drawing":
      return `the page has no words to compare, and what it draws is not what ${file} draws`;
  }
}

function line(l: NoteLeft, file: string, copy: (k: number) => string): string {
  switch (l.k) {
    case "page":
      return `${copy(l.copy)} page ${l.page}: ${differsWord(l.differs, file)}, so its notes may be about other words: not brought: ${l.notes.map(noteWord).join("; ")}.`;
    case "reworded":
      return `${noteWord(l.note)} on page ${l.note.page} (${copy(l.copy)}) is in ${file} already, where it reads ${l.file === "" ? "nothing" : q(l.file)}: left as ${file} has it.`;
    case "signature":
      return `${noteWord(l.note)} on page ${l.note.page} (${copy(l.copy)}) is a signature, which stands for the copy it was given on: not brought.`;
    case "layer":
      return `${noteWord(l.note)} on page ${l.note.page} (${copy(l.copy)}) is on a layer of that copy: not brought.`;
    case "replies":
      return `${plural(l.n, "reply", "replies")} by ${listed(l.authors.map(who))} to notes brought from ${copy(l.copy)}: not asked for, not brought.`;
    case "kind":
      return `${copy(l.copy)} has ${kindWord(l.kind, l.n)} on ${pagesWord(l.pages)} that ${file} has not: ao bring carries notes only, not brought.`;
    case "fields":
      return `${copy(l.copy)} has other values in ${plural(l.names.length, "form field")} (${l.names.slice(0, 8).map((n) => q(n, 40)).join(", ")}${l.names.length > 8 ? ", …" : ""}): ao bring carries notes only, not brought.`;
    case "locked":
      return `${copy(l.copy)} is encrypted, and its owner forbids copying from it: nothing of it is brought.`;
    case "unasked":
      return `No note of the copies holds ${q(l.words)}, marks it or is by such a name: nothing is brought for it.`;
    case "no_author":
      return `No note of the copies is by ${q(l.author)}: ${l.authors.length === 0 ? "they hold no notes" : `their notes are by ${listed(l.authors.map(who))}`}.`;
  }
}

const HEAD: Readonly<Record<Brought, string>> = {
  written: "Brought into",
  nothing: "Nothing to bring into",
  refused: "Not brought into",
};

/** The receipt. */
export function notesBrought(name: string, r: NotesReport, done: Brought): string {
  const copy = (k: number): string => r.copies[k] ?? `copy ${k + 1}`;
  const per = r.copies.map((c, k) => {
    const said = r.counts.filter((x) => x.copy === k).map(countWord);
    const there = r.there[k] ?? 0;
    return `- ${c}: ${said.length === 0 ? "nothing new" : said.join("; ")}${there === 0 ? "" : `; ${there} in ${name} already, not doubled`}`;
  });
  const left = r.left.map((l) => `- ${line(l, name, copy)}`);
  const total = r.holds.reduce((n, h) => n + h.n, 0);
  const by = r.holds.map((h) => `${who(h.author)} ${h.n}`).join(", ");
  return [
    `${HEAD[done]} ${name} from ${r.copies.length} ${r.copies.length === 1 ? "copy" : "copies"}:`,
    ...per,
    ...(left.length === 0 ? [] : ["Not brought as it stood:", ...left]),
    `${name} now holds ${plural(total, "note")}${total === 0 ? "" : ` (${by})`}.`,
    ...(done === "written"
      ? [
          "Checked before writing: every byte of the file as it was is kept, and each note brought reads as its copy has it, its author, dates, colour, words, place and look.",
        ]
      : []),
  ].join("\n");
}
