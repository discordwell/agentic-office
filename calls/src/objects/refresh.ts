// The lists of contents and captions brought up to date, with the pages that a program which has drawn the file knows. A
// number is written only where those pages prove it: that of a heading they name, or of one between two lines on one page.
import { contentsHeld, attr, placesOf, viewOf, type Named } from "@agentic-office/service/core";
import type { OpenDocument } from "@agentic-office/contracts";
import type { Layout } from "../layout.ts";
import { no, only, record, type Given, type Read } from "./unread.ts";

export interface AskedRefresh {
  readonly k: "refresh";
  readonly edit: number;
  /** The page each line is drawn on, and each paragraph in one, by its w14:paraId; null where none are given. */
  readonly pages: ReadonlyMap<string, number> | null;
}

const FORMS = "An edit that brings the lists of contents and captions up to date is { refresh: \"contents\", pages? }, `pages` an object with the page of each line, by its `line` or its paragraph's `para`: { [line]: 3 }.";

const bodyOf = (doc: OpenDocument): Named | undefined => viewOf(doc).wdoc.stories.find((s) => s.scope === "body")?.named;

/** The paragraphs of the body, in cells and controls too, by their w14:paraId; null for an id that several have. */
export function paragraphsBy(doc: OpenDocument): ReadonlyMap<string, number | null> {
  const n = bodyOf(doc);
  const out = new Map<string, number | null>();
  for (const at of n === undefined ? [] : placesOf(n, "w:p")) {
    const id = attr(n as Named, at, "w14", "paraId");
    if (id !== undefined) out.set(id, out.has(id) ? null : at);
  }
  return out;
}

/** Word's largest number of pages. */
const MOST = 32_767;

export function refreshAsked(edit: number, e: Given, layout: Layout): Read<AskedRefresh> {
  const given = e["pages"];
  const pages = given instanceof Map ? null : record(given);
  if (!only(e, ["refresh", "pages"]) || e["refresh"] !== "contents" || (given !== undefined && pages === null)) return no("edit_unread", FORMS);
  const field = layout.lines.find((l) => /⟦field TOC/u.test(l.text));
  if (contentsHeld(layout.doc).length === 0 && field !== undefined)
    return no("no_contents", `ao does not bring the list on the line ${field.line} up to date: it is written as one simple field (w:fldSimple). F9 in Word does, or take its line out and put a new list in.`);
  if (contentsHeld(layout.doc).length === 0)
    return no("no_contents", "The file has no list of contents or captions to bring up to date: put one in with { after, contents }, and give it the pages in a call after that, since it takes room itself.");
  if (pages === null) return { ok: true, value: { k: "refresh", edit, pages: null } };
  const byPara = new Map(layout.lines.flatMap((l) => (l.para === null ? [] : [[l.para, l.line] as const])));
  const lines = new Set<string>(layout.lines.map((l) => l.line));
  const inside = paragraphsBy(layout.doc);
  const out = new Map<string, number>();
  for (const [name, page] of Object.entries(pages)) {
    if (!(typeof page === "number" && Number.isInteger(page) && page > 0 && page <= MOST)) return no("page_unread", `\`pages\` gives ${name} no page: it is the place of the page in the drawn file, counted from 1, whatever number is printed on it.`);
    const line = lines.has(name) ? name : (byPara.get(name) ?? (inside.has(name) ? name : null));
    if (line === null) return no("line_unknown", `The file has no line and no paragraph ${name}.`);
    if ((out.get(line) ?? page) !== page) return no("page_named_twice", `\`pages\` has two pages for the line ${line}, by its \`line\` and by its \`para\`: give one.`);
    out.set(line, page);
  }
  return { ok: true, value: { k: "refresh", edit, pages: out } };
}

/**
 * The page on which a paragraph of the body begins, by its token, from the pages of some elements; null where they do not
 * prove one. A paragraph between two that begin on one page begins there too, but not between two cells of a row, which
 * stand side by side.
 */
export function pageAt(n: Named, given: readonly (readonly [number, number])[]): (paragraph: number) => number | null {
  const end = (el: number): number => n.t.pair[el] ?? el;
  const paragraphs = placesOf(n, "w:p");
  // What begins on a page has its first paragraph there.
  const firsts = given.flatMap(([el, page]) => {
    const first = n.name[el] === "w:p" ? undefined : paragraphs.find((p) => p > el);
    return first === undefined || first > end(el) ? [] : [[first, page] as const];
  });
  const all = [...new Map([...firsts, ...given])].sort(([a], [b]) => a - b);
  return (paragraph) => {
    const rows: (readonly [row: number, cell: number])[] = [];
    for (let el = n.t.parent[paragraph] ?? -1, cell = -1; el >= 0; el = n.t.parent[el] ?? -1)
      if (n.name[el] === "w:tc") cell = el;
      else if (n.name[el] === "w:tr") rows.push([el, cell]);
    const isBeside = ([at]: readonly [number, number]): boolean => rows.some(([row, cell]) => at > row && at < end(row) && !(at > cell && at < end(cell)));
    const exact = all.find(([at]) => at === paragraph);
    if (exact !== undefined) return exact[1];
    const before = all.findLast((x) => x[0] < paragraph && !isBeside(x))?.[1] ?? 1;
    const after = all.find((x) => x[0] > paragraph && !isBeside(x))?.[1];
    return after === before ? after : null;
  };
}
