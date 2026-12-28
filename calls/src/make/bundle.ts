// make, papers bound into one PDF (core/pdf/bundle): their pages in the order given, with a linked list in front and a
// number on each page where these are asked for.
import type { PagesFacts, PagesFileFacts } from "@agentic-office/contracts";
import { bundlePdf } from "@agentic-office/service/core/pdf/bundle";
import type { Note, Refusal, Refused } from "../types.ts";
import type { MadePdf, PdfBundle } from "./types.ts";

const refused = (code: string, said: string, edit: number | null = null): Refused => ({ ok: false, refused: [{ edit, code, said }] });
const headerAt = (file: Uint8Array): number => new TextDecoder("latin1").decode(file.subarray(0, 1024)).indexOf("%PDF-");
/** Words as one line of a page shows them: letters and their marks as one sign, each blank a plain one, and nothing that does not show. */
const shownWords = (text: string): string => text.normalize("NFC").replace(/\s+/gu, " ").replace(/\u2011/gu, "-").replace(/[\p{Cc}\p{Cf}]/gu, "").trim();

function askedWrong({ papers, numbers }: PdfBundle): Refusal[] {
  if (papers.length === 0) return [{ edit: null, code: "no_papers", said: "`papers` names no file: give one or more PDFs." }];
  const wrong = papers.flatMap(({ file, name, pages }, edit): Refusal[] => {
    if (headerAt(file) < 0) return [{ edit, code: "no_pdf", said: `${name} is no PDF. ao draws nothing here: save it as a PDF in the program it is of, and give that.` }];
    if (pages?.length === 0) return [{ edit, code: "no_pages", said: `\`pages\` of ${name} names none: leave it out for all of them.` }];
    const odd = pages?.find((p) => !Number.isSafeInteger(p) || p < 1);
    if (odd !== undefined) return [{ edit, code: "no_such_page", said: `${name} has no page ${odd}: the first is 1.` }];
    return [];
  });
  if (numbers !== undefined && !/\d/u.test(numbers.first)) wrong.push({ edit: null, code: "no_number", said: `"${numbers.first}" has no number in it: write the first page's, as "1" or "Page 1".` });
  return wrong;
}

const plural = (n: number, one: string): string => `${n} ${n === 1 ? one : `${one}s`}`;

/** What of a paper did not come along. */
function behind(f: PagesFileFacts): Note[] {
  const note = (code: string, said: string): Note => ({ code, line: null, said: `Not in the new file from ${f.file ?? "it"}: ${said}.` });
  return [
    ...(f.signatures.length === 0 ? [] : [note("without_signature", `${plural(f.signatures.length, "signature")}, as a signature holds for its own file alone`)]),
    ...(f.scripts ? [note("without_scripts", "its scripts")] : []),
    ...(f.attachments === 0 ? [] : [note("without_attachments", `${plural(f.attachments, "file")} attached to it`)]),
    ...(f.secondLayer ? [note("without_xfa", "the second layer of its form (XFA)")] : []),
    ...(f.droppedLinks === 0 ? [] : [note("without_links", `${plural(f.droppedLinks, "link")} to pages of it that were left out`)]),
    ...(f.renamed.length === 0 ? [] : [{ code: "fields_renamed", line: null, said: `${plural(f.renamed.length, "form field")} of ${f.file ?? "it"} took another name, as another paper has one of that name: ${f.renamed.slice(0, 5).map((r) => `${r.was} is ${r.now}`).join(", ")}${f.renamed.length > 5 ? " and more" : ""}.` }]),
  ];
}

const pagesSaid = (pages: readonly number[]): string => `${pages.length === 1 ? "page" : "pages"} ${pages.slice(0, 10).join(", ")}${pages.length > 10 ? " and more" : ""}`;
const notesOf = (facts: PagesFacts, over: readonly number[], cut: readonly number[]): Note[] => [
  ...facts.files.flatMap(behind),
  ...(facts.tags === "dropped" ? [{ code: "without_tags", line: null, said: "The papers' marks for screen readers are not in the new file." }] : []),
  ...(over.length === 0 ? [] : [{ code: "number_over_words", line: null, said: `The number lies over words of ${pagesSaid(over)}, or under a field there, as nothing is free to the paper's edge.` }]),
  ...(cut.length === 0 ? [] : [{ code: "number_cut", line: null, said: `The number does not fit on ${pagesSaid(cut)}, which ${cut.length === 1 ? "is" : "are"} too small for it.` }]),
];

export async function pdfBundle(ask: PdfBundle): Promise<MadePdf | Refused> {
  const wrong = askedWrong(ask);
  if (wrong.length > 0) return { ok: false, refused: wrong };
  const { papers, contents, numbers, title, author, now = new Date() } = ask;
  const made = await bundlePdf({
    papers: papers.map(({ file, name, pages, turn }) => ({ name: shownWords(name), bytes: file.subarray(headerAt(file)), turn: turn ?? 0, pages: pages === undefined ? null : pages.map((p) => ({ from: p, to: p })) })),
    list: contents === undefined ? null : shownWords(contents.title),
    numbers: numbers === undefined ? null : { first: shownWords(numbers.first), at: numbers.at ?? "bottom centre" },
    about: { title: title ?? contents?.title ?? null, author: author ?? null, made: now },
  });
  if (!made.ok) {
    if (made.why === "letters") return refused("letters_missing", `The typeface that every PDF reader has holds no ${made.letters.map((l) => `"${l}"`).join(", ")}: name the papers and the list without ${made.letters.length === 1 ? "it" : "them"}.`);
    const said = { encrypted: `${made.file} is encrypted: give a copy without its password.`, unreadable: `${made.file} does not read as a PDF: ${made.detail}.`, no_pages: `${made.file} has no pages.`, not_in_it: `${made.detail}.` }[made.why];
    return refused(made.why === "not_in_it" ? "no_such_page" : made.why === "unreadable" ? "file_unreadable" : made.why, said, made.at);
  }
  let at = made.front + 1;
  const places = papers.map(({ name }, k) => {
    const pages = made.counts[k] ?? 0;
    const page = at;
    at += pages;
    return { name, page, pages };
  });
  return { ok: true, format: "pdf", file: made.bytes, pages: at - 1, papers: places, notes: notesOf(made.facts, made.over, made.cut) };
}
