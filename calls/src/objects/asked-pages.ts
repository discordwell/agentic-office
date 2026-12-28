// The typed edits of pages read: a header or footer, another page for a section, a new section.
import type { TypedLines } from "@agentic-office/service/folder";
import { sectionsOf } from "../file.ts";
import type { Laid, Layout } from "../layout.ts";
import { sentence } from "../said.ts";
import { headLines } from "./sections.ts";
import type { HeadPages, Page } from "./types.ts";
import { no, only, record, UNHELD, type Given, type Read } from "./unread.ts";

export type AskedPages =
  | {
      readonly k: "head";
      readonly edit: number;
      readonly which: "header" | "footer";
      readonly pages: HeadPages;
      readonly section: number | undefined;
      readonly typed: Extract<TypedLines, { ok: true }>;
    }
  | { readonly k: "page"; readonly edit: number; readonly section: number; readonly page: Page }
  | { readonly k: "section"; readonly edit: number; readonly before: Laid; readonly page: Page };

const FORMS =
  "An edit of pages is { head: \"header\" or \"footer\", text, pages?, section? }, { section, page } with the section's place from 1, or { before, section: page } for a new section from a line on.";
const PAGE =
  "A page is { paper?, orientation?, margins?, columns?, numbersFrom?, start? }: paper A3, A4, A5, Letter, Legal or { width, height } in points, orientation portrait or landscape, margins { top?, right?, bottom?, left? } in points, columns from 1 to 16, numbersFrom a number or null, start nextPage, continuous, evenPage or oddPage.";
/** Word's largest page, in points. */
const MOST = 1584;

const number = (x: unknown, least: number, most: number): boolean => typeof x === "number" && x >= least && x <= most;
const whole = (x: unknown, least: number, most: number): boolean => number(x, least, most) && Number.isInteger(x);

/** Each key of a page, and what a value of it is. */
const PAGE_KEYS: Readonly<Record<keyof Page, (x: unknown) => boolean>> = {
  paper: (x) => ["A3", "A4", "A5", "Letter", "Legal"].includes(x as string) || lengths(x, ["width", "height"], 72, true),
  orientation: (x) => x === "portrait" || x === "landscape",
  margins: (x) => lengths(x, ["top", "right", "bottom", "left"], 0, false),
  columns: (x) => whole(x, 1, 16),
  numbersFrom: (x) => x === null || whole(x, 0, 32767),
  start: (x) => ["nextPage", "continuous", "evenPage", "oddPage"].includes(x as string),
};
function lengths(x: unknown, keys: readonly string[], least: number, all: boolean): boolean {
  const r = record(x);
  return r !== null && only(r, keys) && Object.values(r).every((v) => number(v, least, MOST)) && (all ? keys.every((k) => r[k] !== undefined) : Object.keys(r).length > 0);
}

function pageIn(x: unknown): Read<Page> {
  const e = record(x);
  const given = Object.entries(e ?? {}).filter(([, v]) => v !== undefined);
  const read = e !== null && given.every(([k, v]) => k in PAGE_KEYS && PAGE_KEYS[k as keyof Page](v));
  return read ? { ok: true, value: Object.fromEntries(given) as Page } : no("page_unread", PAGE);
}

function sectionIn(x: unknown, layout: Layout): Read<number> {
  const count = sectionsOf(layout).length;
  if (whole(x, 1, count)) return { ok: true, value: x as number };
  return no("section_unknown", `The file has ${count === 1 ? "one section" : `${count} sections`}: \`section\` is its place, from 1${count === 1 ? "" : ` to ${count}`}.`);
}

function headAsked(edit: number, e: Given, layout: Layout): Read<AskedPages> {
  const { head, text, pages = "all", section } = e;
  if (!only(e, ["head", "text", "pages", "section"]) || (head !== "header" && head !== "footer") || typeof text !== "string")
    return no("edit_unread", FORMS);
  if (pages !== "all" && pages !== "first" && pages !== "even") return no("edit_unread", "`pages` is \"all\", \"first\" or \"even\".");
  if (UNHELD.test(text)) return no("text_unread", "`text` holds a character that no Word file can.");
  const at = section === undefined ? { ok: true as const, value: undefined } : sectionIn(section, layout);
  if (!at.ok) return at;
  const typed = headLines(text, layout);
  if (!typed.ok) return no(typed.code, sentence(typed.said));
  return { ok: true, value: { k: "head", edit, which: head, pages, section: at.value, typed } };
}

function sectionAsked(edit: number, e: Given, { lines }: Layout): Read<AskedPages> {
  if (!only(e, ["before", "section"]) || typeof e["before"] !== "string") return no("edit_unread", FORMS);
  const page = pageIn(e["section"]);
  if (!page.ok) return page;
  const k = lines.findIndex((l) => l.line === e["before"]);
  const before = lines[k];
  if (before === undefined) return no("line_unknown", `The file has no line ${e["before"]}.`);
  if (before.scope !== "body" || before.path.length !== 1 || before.kind === "section_mark")
    return no("no_section_here", `The line ${before.line} is ${before.scope === "body" ? "no line of its own in the body" : "not in the body"}, where alone a section can start: name a paragraph, a heading or a table's own line of the body.`);
  const above = lines.slice(0, k).findLast((l) => l.scope === "body");
  if (above === undefined) return no("no_section_here", `The line ${before.line} is the body's first: give the first section its page with { section: 1, page }.`);
  if (above.kind === "section_mark") return no("no_section_here", `A section starts at the line ${before.line} already: give it its page with { section, page }.`);
  return { ok: true, value: { k: "section", edit, before, page: page.value } };
}

const NO_SECTION = "The file states no page at all, as some programs leave it, so there is none to change and no header can go on it: Word gives it one when it saves it.";

export function pagesAsked(edit: number, e: Given, layout: Layout): Read<AskedPages> {
  if (sectionsOf(layout).length === 0 && ["head", "page", "section"].some((k) => e[k] !== undefined)) return no("no_section", NO_SECTION);
  if (e["head"] !== undefined) return headAsked(edit, e, layout);
  if (e["before"] !== undefined) return sectionAsked(edit, e, layout);
  if (!only(e, ["section", "page"]) || e["page"] === undefined) return no("edit_unread", FORMS);
  const [section, page] = [sectionIn(e["section"], layout), pageIn(e["page"])];
  if (!section.ok) return section;
  if (!page.ok) return page;
  if (Object.keys(page.value).length === 0) return no("page_unread", PAGE);
  return { ok: true, value: { k: "page", edit, section: section.value, page: page.value } };
}
