// What a PDF still holds that a person would want to know before it leaves the house: notes, empty fields, earlier states
// of the file, layers that do not show, attached files, scripts and signatures. Read from its objects; no page is drawn.
import { openObjects, refOf, type ObjectDoc, type PdfValue } from "@agentic-office/service/core/pdf/objects";
import { catalogLeft } from "@agentic-office/service/core/pdf/pages";
import { annotsOf, at, catalogOf, layerNames, nameAt, nameTree, pageTree, pdfDate, readMeta, terminalFields, textAt } from "@agentic-office/service/core/pdf/read";
import type { Refusal } from "../types.ts";
import { counted, LOCAL, nameHeld, propertyHeld, short } from "./office.ts";
import type { Held } from "./types.ts";

/** The marks a person puts on a page: a link and a form's box are none, nor is the window that a note opens in. */
export const NOTES: ReadonlySet<string> = new Set(["Text", "FreeText", "Highlight", "Underline", "StrikeOut", "Squiggly", "Ink", "Stamp", "Square", "Circle", "Line", "Polygon", "PolyLine", "Caret", "FileAttachment", "Redact"]);

interface Annot {
  readonly ref: string;
  readonly page: number;
  readonly author: string;
  readonly date: string;
  readonly text: string;
  readonly kind: string;
  /** The one it answers. */
  readonly to: string | null;
  /** A reviewer's word on the one it answers, "Completed", and no words of its own. */
  readonly state: string | null;
}

function notesOf(doc: ObjectDoc): Annot[] {
  return annotsOf(doc, pageTree(doc)).flatMap(({ ref, subtype, page }) => {
    if (!NOTES.has(subtype)) return [];
    const a: PdfValue = { t: "ref", v: ref };
    const irt = a.t === "ref" ? doc.get(ref) : null;
    const to = irt?.t === "dict" ? refOf(irt.v.get("IRT")) : null;
    return [{ ref, page: page + 1, author: textAt(doc, a, "T")?.trim() ?? "", date: pdfDate(textAt(doc, a, "M") ?? "") ?? "", text: textAt(doc, a, "Contents") ?? "", kind: subtype, to, state: textAt(doc, a, "State") }];
  });
}

function commentsHeld(doc: ObjectDoc): Held[] {
  const all = notesOf(doc);
  const known = new Set(all.map((a) => a.ref));
  return all.flatMap((a): Held[] => {
    if (a.to !== null && known.has(a.to)) return [];
    const under = all.filter((x) => x.to === a.ref);
    const answers = under.filter((x) => x.state === null).map(({ author, date, text }) => ({ author, date, text }));
    const settled = under.some((x) => x.state === "Completed" || x.state === "Accepted");
    const more = answers.length === 0 ? "" : `, with ${counted(answers.length, "answer")}`;
    const words = a.text.trim() === "" ? "" : `: "${short(a.text)}"`;
    return [{ kind: "comment", author: a.author, date: a.date, text: a.text, settled, answers, count: 1, lines: [], pages: [a.page], said: `A note by ${a.author === "" ? "nobody named" : a.author} lies on page ${a.page}${more}${words}.` }];
  });
}

/** The fields of its form that hold nothing: words, choices, and a signature nobody has given. */
function fieldsHeld(doc: ObjectDoc): Held[] {
  const pages = pageTree(doc);
  const pageOf = new Map(annotsOf(doc, pages).map((a) => [a.ref, a.page + 1] as const));
  return terminalFields(doc).flatMap((f): Held[] => {
    // A box may stay unticked, and a button holds nothing.
    if (f.type !== "Tx" && f.type !== "Ch" && f.type !== "Sig") return [];
    const value = at(doc, { t: "ref", v: f.ref }, "V");
    const empty = value === null || (value.t === "str" && value.v.length === 0) || (value.t === "array" && value.v.length === 0);
    const on = [...new Set(f.widgets.flatMap((w) => pageOf.get(w) ?? []))];
    if (!empty || on.length === 0) return [];
    return [{ kind: "open_place", name: f.fullName, place: "field", mark: "", count: 1, lines: [], pages: on, said: `The field "${f.fullName}" on page ${on.join(", ")} is ${f.type === "Sig" ? "not signed" : "empty"}.` }];
  });
}

/** Files on somebody's disk that its links open or run. */
function pathsHeld(doc: ObjectDoc): Held[] {
  return annotsOf(doc, pageTree(doc)).flatMap(({ ref, page }): Held[] => {
    const action = at(doc, { t: "ref", v: ref }, "A");
    const does = nameAt(doc, action, "S");
    const file = does === "Launch" || does === "GoToR" ? at(doc, action, "F") : null;
    const path = does === "URI" ? (textAt(doc, action, "URI") ?? "") : file?.t === "str" ? (textAt(doc, action, "F") ?? "") : (textAt(doc, file, "UF") ?? textAt(doc, file, "F") ?? "");
    return path === "" || (does === "URI" && !LOCAL.test(path)) ? [] : [{ kind: "path", path, as: "link", count: 1, lines: [], pages: [page + 1], said: `A link on page ${page + 1} leads to ${short(path)}.` }];
  });
}

export async function pdfHolds(file: Uint8Array): Promise<Held[] | Refusal> {
  const opened = await openObjects(file);
  if (!opened.ok) {
    const { reason } = opened.refusal;
    return { edit: null, code: reason === "encrypted" ? "encrypted" : "file_unreadable", said: reason === "encrypted" ? "The file is encrypted: only its password opens it." : "The file does not read as a PDF." };
  }
  const { doc } = opened;
  const meta = readMeta(doc);
  const left = catalogLeft(doc);
  const names = at(doc, catalogOf(doc), "Names");
  const files = nameTree(doc, at(doc, names, "EmbeddedFiles")).map((e) => textAt(doc, e.value, "UF") ?? textAt(doc, e.value, "F") ?? e.key);
  const signed = terminalFields(doc).filter((f) => f.type === "Sig" && at(doc, { t: "ref", v: f.ref }, "V") !== null).length;
  const earlier = doc.revisions.length - 1;
  return [
    ...commentsHeld(doc),
    ...fieldsHeld(doc),
    ...[...layerNames(doc).off].map((text): Held => ({ kind: "hidden", what: "layer", text, count: 1, lines: [], said: `The layer "${text}" does not show.` })),
    ...(meta.author === null || meta.author.trim() === "" ? [] : [nameHeld(meta.author.trim(), "author", "as its author")]),
    ...([["title", meta.title], ["subject", meta.subject], ["keywords", meta.keywords]] as const).flatMap(([name, value]) => (value === null || value.trim() === "" ? [] : [propertyHeld(name, value)])),
    ...pathsHeld(doc),
    ...files.map((name): Held => ({ kind: "embedded", file: name, count: 1, lines: [], said: `A whole file is attached to it: ${name}.` })),
    ...(left.scripts ? [{ kind: "macros" as const, count: 1, lines: [], said: "It holds scripts." }] : []),
    ...(signed > 0 ? [{ kind: "signature" as const, count: signed, lines: [], said: `It is signed${signed === 1 ? "" : ` ${signed} times`}.` }] : []),
    ...(earlier > 0 ? [{ kind: "left_in_file" as const, text: "", in: "earlier states of the file", count: earlier, lines: [], said: `It holds ${counted(earlier, "earlier state")} of itself, each with all that was in it then.` }] : []),
  ];
}
