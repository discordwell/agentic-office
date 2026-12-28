// The edits of a call that are of whole pages: the list of the pages that the file has from then on, or a page that goes.
import type { PagesFacts, PagesFileFacts, SessionAttachments } from "@agentic-office/contracts";
import { pageCountOf } from "@agentic-office/service/core/pdf/pages";
import type { AskedPage, FileId, PageTurn, PdfOp } from "@agentic-office/types";
import type { Note, Refusal } from "../types.ts";
import { has, shown, type Raw } from "./marks.ts";
import type { Read } from "./open.ts";
import { refuse } from "./said.ts";
import { staying } from "./same-pages.ts";

/** How many pages each file has that an edit takes pages from, or why it gives none. */
export type Counts = ReadonlyMap<Uint8Array, number | "encrypted" | "unreadable">;

/** A page of the list, with the edit that asks for it. `own` and `page`: from 0. */
type Item = { readonly k: number } & (
  | { readonly own: number; readonly turn: PageTurn }
  | { readonly from: Uint8Array; readonly page: number; readonly turn: PageTurn }
  | { readonly blank: readonly [number, number] | null }
);
export interface PageList {
  readonly items: readonly Item[];
  /** The edit by which each page goes, by its place in the file given. */
  readonly gone: ReadonlyMap<number, number>;
}

const isRaw = (v: unknown): v is Raw => typeof v === "object" && v !== null && !Array.isArray(v);
const goes = (e: Raw): number | null => (typeof e["remove"] === "string" && /^p\d+$/u.test(e["remove"]) ? Number(e["remove"].slice(1)) - 1 : null);

/** Whether an edit is one of whole pages. */
export const ofPages = (e: unknown): e is Raw => isRaw(e) && (("pages" in e && !("running" in e)) || goes(e) !== null);

export async function countsOf(edits: readonly unknown[]): Promise<Counts> {
  const out = new Map<Uint8Array, number | "encrypted" | "unreadable">();
  for (const e of edits.filter(ofPages))
    for (const p of Array.isArray(e["pages"]) ? e["pages"] : []) {
      const from: unknown = isRaw(p) ? p["from"] : null;
      if (!(from instanceof Uint8Array) || out.has(from)) continue;
      const n = await pageCountOf(from);
      out.set(from, typeof n === "string" ? n : n.count);
    }
  return out;
}

const TURNS: readonly unknown[] = [undefined, 0, 90, 180, 270];
const isLength = (v: unknown): v is number => typeof v === "number" && v >= 3 && v <= 14400;

/** What one entry of `pages` asks for, or why it cannot be read as `[code, sentence]`. */
function itemsOf(k: number, p: unknown, count: number, counts: Counts): Item[] | readonly [string, string] {
  const own = (n: unknown, turn: PageTurn): Item[] | readonly [string, string] =>
    Number.isInteger(n) && (n as number) >= 1 && (n as number) <= count
      ? [{ k, own: (n as number) - 1, turn }]
      : ["page_not_found", `The file has ${count} page${count === 1 ? "" : "s"}, and no page ${shown(n)}: a page is named by its number, from 1`];
  if (!isRaw(p)) return own(p, 0);
  const more = Object.keys(p).find((key) => !(has(p, "blank") ? ["blank", "width", "height"] : ["from", "page", "turn"]).includes(key));
  if (more !== undefined) return ["edit_unread", `A page of the list has no \`${more}\`: it is a number, \`{ page, turn }\`, \`{ from, page, turn }\` or \`{ blank: true, width, height }\``];
  if (!TURNS.includes(p["turn"])) return ["edit_unread", "`turn` is 90, 180 or 270, clockwise"];
  const turn = (p["turn"] ?? 0) as PageTurn;
  const { from, page, width, height } = p;
  if (from !== undefined) {
    if (!(from instanceof Uint8Array)) return ["edit_unread", "`from` is another PDF, as bytes"];
    const n = counts.get(from) ?? "unreadable";
    if (n === "encrypted") return ["source_encrypted", "The other PDF is encrypted, so that no page of it can be taken: it can once it is saved without a password"];
    if (n === "unreadable") return ["source_unreadable", "`from` does not read as a PDF with pages"];
    if (page === undefined) return Array.from({ length: n }, (_, i) => ({ k, from, page: i, turn }));
    return Number.isInteger(page) && (page as number) >= 1 && (page as number) <= n
      ? [{ k, from, page: (page as number) - 1, turn }]
      : ["page_not_found", `The other PDF has ${n} page${n === 1 ? "" : "s"}, and no page ${shown(page)}`];
  }
  if (p["blank"] === true) {
    if (width === undefined && height === undefined) return [{ k, blank: null }];
    return isLength(width) && isLength(height) ? [{ k, blank: [width, height] }] : ["edit_unread", "A blank page has a `width` and a `height`, from 3 to 14400 points, or neither"];
  }
  return own(page, turn);
}

/** The page list that the edits of a call make, null where they leave every page as it is, and why any of them is refused. */
export function pageList(edits: readonly (readonly [number, unknown])[], count: number, counts: Counts): { readonly list: PageList | null; readonly refused: readonly Refusal[] } {
  const refused: Refusal[] = [];
  const all = Array.from({ length: count }, (_, i) => i);
  const gone = new Map<number, number>();
  let whole: { readonly k: number; readonly items: readonly Item[] } | null = null;
  for (const [k, e] of edits) {
    if (!ofPages(e)) continue;
    const page = goes(e);
    if (page !== null) {
      if (page < 0 || page >= count) refused.push(refuse(k, "line_not_found", `The file has no line "${shown(e["remove"])}": it has ${count} page${count === 1 ? "" : "s"}`));
      else if (!gone.has(page)) gone.set(page, k);
      continue;
    }
    if (whole !== null) {
      refused.push(refuse(k, "edits_overlap", "Another edit of the call lists the pages already: one list holds all that the file has from then on"));
      continue;
    }
    if (!Array.isArray(e["pages"])) {
      refused.push(refuse(k, "edit_unread", "`pages` is the list of the pages that the file has from then on, as `[2, 1, { page: 3, turn: 90 }]`"));
      continue;
    }
    const read = Array.from(e["pages"] as unknown[], (p) => itemsOf(k, p, count, counts));
    const no = read.find((r): r is readonly [string, string] => typeof r[0] === "string");
    const items = no === undefined ? read.flatMap((r) => r as Item[]) : [];
    const owns = items.flatMap((i) => ("own" in i ? [i.own] : []));
    const twice = owns.find((n, i) => owns.indexOf(n) !== i);
    if (no !== undefined) refused.push(refuse(k, ...no));
    else if (items.length === 0) refused.push(refuse(k, "pages_empty", "A PDF has one page at least"));
    else if (twice !== undefined) refused.push(refuse(k, "page_twice", `Page ${twice + 1} is in \`pages\` twice. A copy of it is \`{ from: file, page: ${twice + 1} }\`, with the file's own bytes`));
    else whole = { k, items };
  }
  if (whole !== null)
    for (const [page, k] of gone)
      if (whole.items.some((i) => "own" in i && i.own === page)) refused.push(refuse(k, "edits_overlap", `Another edit of the call lists the pages, and page ${page + 1} among them: leave it out there`));
  if (gone.size === count && whole === null) refused.push(refuse([...gone.values()].at(-1) ?? null, "pages_empty", "A PDF has one page at least: another page can come in its place with `{ pages: [{ blank: true }] }`"));
  if (whole === null && gone.size === 0) return { list: null, refused };
  const items = whole?.items ?? all.filter((n) => !gone.has(n)).map((own): Item => ({ k: 0, own, turn: 0 }));
  const left = new Set(items.flatMap((i) => ("own" in i ? [i.own] : [])));
  if (whole !== null) for (const n of all) if (!left.has(n) && !gone.has(n)) gone.set(n, whole.k);
  const same = items.length === count && items.every((i, n) => "own" in i && i.own === n && i.turn === 0);
  return { list: same ? null : { items, gone }, refused };
}

/** The pages of the file given that a list takes out, turns or puts elsewhere among the rest, from 0. The rest only have another number. */
export function changedBy({ items, gone }: PageList): readonly number[] {
  const owns = items.flatMap((i) => ("own" in i ? [i] : []));
  const stay = staying(owns.map((o) => o.own));
  return [...gone.keys(), ...owns.flatMap((o, n) => (o.turn !== 0 || !stay.has(n) ? [o.own] : []))];
}

/** Where the pages `read` of the file given stand in the list, and those that come in with it: what is read of the file it makes. */
export const readAfter = ({ items }: PageList, read: ReadonlySet<number>): Set<number> => new Set(items.flatMap((i, now) => ("own" in i && !read.has(i.own) ? [] : [now])));

/** The list as the core's own operation on the file as it was read, and the other files that it takes pages from. */
export function pagesOp({ items }: PageList, { model }: Read): { readonly op: PdfOp; readonly attachments: SessionAttachments } {
  const files = [...new Set(items.flatMap((i) => ("from" in i ? [i.from] : [])))];
  const idOf = (from: Uint8Array): FileId => `pages-of:${files.indexOf(from)}` as FileId;
  const pages = items.flatMap((i): AskedPage[] => {
    if ("blank" in i) return [{ blank: { paper: null, landscape: null, ...(i.blank === null ? {} : { size: i.blank }) } }];
    if ("from" in i) return [{ file: idOf(i.from), page: i.page + 1, turn: i.turn }];
    const page = model.pages[i.own];
    return page === undefined ? [] : [{ own: page.key, turn: i.turn }];
  });
  const byId = new Map(files.map((f) => [idOf(f), f] as const));
  const read: SessionAttachments["read"] = (id) => {
    const bytes = byId.get(id);
    return Promise.resolve(bytes === undefined ? null : { name: "the other file", bytes });
  };
  return { op: { op: "pages", pages }, attachments: { list: () => [], find: () => ({ nearest: [] }), read } };
}

const listed = (names: readonly string[]): string => names.map((n) => `"${n}"`).join(", ");

/** What went with the pages, or did not come with them, that somebody should know of. */
export function pageNotes({ files, tags }: PagesFacts): Note[] {
  const note = (code: string, said: string): Note => ({ code, line: null, said });
  const of = (f: PagesFileFacts): Note[] => {
    const whose = f.file === null ? "the file" : "the other PDF";
    return [
      ...f.renamed.map((r) => note("field_renamed", `The field "${r.was}" of ${whose} is "${r.now}" here, as the form has another field of that name.`)),
      ...f.apart.map((a) => note("not_worked_out", `"${a.field}" was worked out from ${listed(a.of)}, which ${a.of.length === 1 ? "is" : "are"} not in the file with it. ${a.now === null ? "It keeps the value it has." : "Fields of the same names that are there are read in their place: look at its value."}`)),
      ...(f.unread.fields.length + f.unread.pages.length === 0
        ? []
        : [note("script_unsure", `A script ${f.unread.fields.length > 0 ? `of ${listed(f.unread.fields)}` : `on page ${f.unread.pages.join(", ")} of ${whose}`} may still name fields by the names they had before.`)]),
      ...(f.signatures.length === 0 ? [] : [note("signature_left_out", `The signature${f.signatures.length === 1 ? "" : "s"} in ${listed(f.signatures.map((s) => s.field))} did not come with the pages: a signature holds for its own file alone.`)]),
      ...(f.droppedBookmarks.length === 0 || f.file !== null ? [] : [note("headings_out", `The outline has no ${listed(f.droppedBookmarks)} now, whose page is out.`)]),
      ...(f.listedAgain.length === 0 ? [] : [note("listed_once", `Page ${f.listedAgain.join(", ")} of ${whose} stood in it more than once, and does so no more.`)]),
      ...(f.droppedLinks === 0 ? [] : [note("links_out", `${f.droppedLinks} link${f.droppedLinks === 1 ? "" : "s"} of ${whose} led to a page that is not here, and ${f.droppedLinks === 1 ? "is" : "are"} out.`)]),
      ...(f.labels === null ? [] : [note("page_labels_out", `Viewers called the pages of ${whose} "${f.labels.first}" to "${f.labels.last}", and number them from 1 now.`)]),
      ...(f.scripts || f.attachments > 0 ? [note("left_in_other_file", `The other PDF's own ${[...(f.scripts ? ["scripts"] : []), ...(f.attachments > 0 ? ["attached files"] : [])].join(" and ")} did not come with its pages.`)] : []),
      ...(f.secondLayer && f.file === null ? [note("form_layer_taken_out", "The form kept its values in a second layer (XFA) too, which describes the pages as they were: that layer is taken out, and every viewer shows the fields.")] : []),
    ];
  };
  return [...files.flatMap(of), ...(tags === "dropped" ? [note("tags_out", "The structure that a screen reader follows is out: it is kept while every page of the file stays and no other PDF's page comes in.")] : [])];
}
