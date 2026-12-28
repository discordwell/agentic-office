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

/** The paragraphs of the body, in cells and controls too, by their w14:paraId. */
export function paragraphsBy(doc: OpenDocument): ReadonlyMap<string, number> {
  const n = bodyOf(doc);
  return new Map(n === undefined ? [] : placesOf(n, "w:p").flatMap((at) => [attr(n, at, "w14", "paraId")].flatMap((id) => (id === undefined ? [] : [[id, at] as const]))));
}

export function refreshAsked(edit: number, e: Given, layout: Layout): Read<AskedRefresh> {
  const given = e["pages"];
  const pages = given instanceof Map ? null : record(given);
  if (!only(e, ["refresh", "pages"]) || e["refresh"] !== "contents" || (given !== undefined && pages === null)) return no("edit_unread", FORMS);
  if (contentsHeld(layout.doc).length === 0)
    return no("no_contents", "The file has no list of contents or captions to bring up to date: put one in with { after, contents }, and give it the pages in a call after that, since it takes room itself.");
  if (pages === null) return { ok: true, value: { k: "refresh", edit, pages: null } };
  const byPara = new Map(layout.lines.flatMap((l) => (l.para === null ? [] : [[l.para, l.line] as const])));
  const lines = new Set<string>(layout.lines.map((l) => l.line));
  const inside = paragraphsBy(layout.doc);
  const out = new Map<string, number>();
  for (const [name, page] of Object.entries(pages)) {
    if (!(typeof page === "number" && Number.isInteger(page) && page > 0)) return no("page_unread", `\`pages\` gives ${name} no page: it is the place of the page in the drawn file, counted from 1, whatever number is printed on it.`);
    const line = lines.has(name) ? name : (byPara.get(name) ?? (inside.has(name) ? name : null));
    if (line === null) return no("line_unknown", `The file has no line and no paragraph ${name}.`);
    out.set(line, page);
  }
  return { ok: true, value: { k: "refresh", edit, pages: out } };
}

/** The page of the element at a token of the body, from those of some others, by their tokens; null where they do not prove one. */
export function pageAt(given: readonly (readonly [number, number])[]): (at: number) => number | null {
  const all = [...given].sort(([a], [b]) => a - b);
  return (at) => {
    let [from, to] = [0, all.length];
    while (from < to) {
      const half = (from + to) >> 1;
      if ((all[half]?.[0] ?? 0) < at) from = half + 1;
      else to = half;
    }
    const next = all[from];
    if (next?.[0] === at) return next[1];
    return next !== undefined && next[1] === (all[from - 1]?.[1] ?? 1) ? next[1] : null;
  };
}
