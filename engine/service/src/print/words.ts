// The print settings a person writes after a Word file's, workbook's, deck's or picture's name, each part after a `·`:
// `talk.pptx · 3 slides a page, lines for notes · Letter`, `budget.xlsx · sheets "Costs", "Staff"`, `report.docx ·
// with changes`. Read into PrintSettings, and written back the same way. A word not read is refused with the forms
// the file's kind takes, never passed over.
import type { DeckPages, HandoutPaper, PrintSettings, SlidesPerPage } from "@agentic-office/types";

export type PrintKind = PrintSettings["kind"];

/** The kind of file drawn by its name, or null for one ao does not draw. */
export function printKind(name: string): PrintKind | null {
  if (/\.p[po][ts][xm]$/iu.test(name)) return "deck";
  if (/\.xl[st][xm]$/iu.test(name)) return "workbook";
  if (/\.do[ct][xm]$/iu.test(name)) return "word";
  return PICTURE.test(name) ? "picture" : null;
}

/** A picture's name, of a kind ao reads or one it names as not read (core/pdf/pictures). */
const PICTURE = /\.(?:jpe?g|jpe|jfif|png|tiff?|hei[cf]|webp|avif|gif|bmp|jp2)$/iu;

export const PRINT_FORMS: Readonly<Record<PrintKind, string>> = {
  deck: "`slides` (one a page, the default), `3 slides a page` (1, 2, 3, 4, 6 or 9), `3 slides a page, lines for notes`, `slides with notes`, `A4` or `Letter` for a handout, `hidden slides too`",
  workbook: '`sheets "Costs", "Staff"` (only those), `as set` (the file\'s own scale and page breaks)',
  word: "`with changes` (tracked changes shown as Word marks them)",
  picture: "`A4` or `Letter`",
};

const PER_PAGE: ReadonlySet<number> = new Set([1, 2, 3, 4, 6, 9]);
const HANDOUT =
  /^(\d+)\s+slides?\s+(?:a|per|to\s+a)\s+(?:page|sheet)$/iu;
const SHEETS = /^sheets?\s+("[^"]+"(?:\s*,\s*(?:and\s+)?"[^"]+")*)$/iu;

export type PrintRead =
  | { readonly ok: true; readonly settings: PrintSettings }
  | { readonly ok: false; readonly why: string };

const notRead = (kind: PrintKind, part: string): PrintRead => ({
  ok: false,
  why: `"${part}" is not a print setting ao reads for a ${kind === "word" ? "Word file" : kind}: write ${PRINT_FORMS[kind]}`,
});

interface DeckAsk {
  pages: DeckPages | null;
  paper: HandoutPaper | null;
  lines: boolean;
  hidden: boolean;
}

/** One `·` part of a deck's settings into `ask`; a refusal's words when it is not one. */
function deckPart(ask: DeckAsk, part: string): string | null {
  const p = part.toLowerCase();
  const handout = HANDOUT.exec(part);
  const set = (pages: DeckPages): string | null => {
    if (ask.pages !== null) return `"${part}" is a second way to lay the slides out: write one`;
    ask.pages = pages;
    return null;
  };
  if (p === "slides") return set({ as: "slides" });
  if (p === "slides with notes" || p === "notes pages") return set({ as: "notes" });
  if (p === "a4" || p === "letter") {
    ask.paper = p === "a4" ? "A4" : "Letter";
    return null;
  }
  if (p === "lines for notes") {
    ask.lines = true;
    return null;
  }
  if (p === "hidden slides too") {
    ask.hidden = true;
    return null;
  }
  if (handout === null) return "";
  const n = Number(handout[1]);
  if (!PER_PAGE.has(n))
    return `"${part}": a handout takes 1, 2, 3, 4, 6 or 9 slides a page, as \`3 slides a page\``;
  return set({ as: "handout", perPage: n as SlidesPerPage, lines: false, paper: null });
}

function deckOf(parts: readonly string[]): PrintRead {
  const ask: DeckAsk = { pages: null, paper: null, lines: false, hidden: false };
  for (const part of parts) {
    const why = deckPart(ask, part);
    if (why === "") return notRead("deck", part);
    if (why !== null) return { ok: false, why };
  }
  const pages = ask.pages ?? { as: "slides" };
  if (pages.as !== "handout" && (ask.paper !== null || ask.lines))
    return {
      ok: false,
      why: `${ask.lines ? "lines for notes" : ask.paper} is for a handout, as \`3 slides a page, lines for notes · ${ask.paper ?? "A4"}\`: slides and notes pages print at the deck's own size`,
    };
  const laid: DeckPages =
    pages.as === "handout" ? { ...pages, lines: ask.lines, paper: ask.paper } : pages;
  return { ok: true, settings: { kind: "deck", pages: laid, hidden: ask.hidden } };
}

function workbookOf(parts: readonly string[]): PrintRead {
  let sheets: string[] | null = null;
  let asSet = false;
  for (const part of parts) {
    const m = SHEETS.exec(part);
    if (part.toLowerCase() === "as set") asSet = true;
    else if (m !== null) sheets = [...(m[1] ?? "").matchAll(/"([^"]+)"/gu)].map((x) => x[1] ?? "");
    else return notRead("workbook", part);
  }
  return { ok: true, settings: { kind: "workbook", sheets, asSet } };
}

function pictureOf(parts: readonly string[]): PrintRead {
  const papers: Readonly<Record<string, HandoutPaper>> = { a4: "A4", letter: "Letter" };
  const other = parts.find((p) => papers[p.toLowerCase()] === undefined);
  if (other !== undefined) return notRead("picture", other);
  return { ok: true, settings: { kind: "picture", paper: papers[parts.at(-1)?.toLowerCase() ?? ""] ?? null } };
}

/** The settings after a file's name, `·` between parts, or commas outside a sheet's quotes; none: the kind's defaults. */
export function readPrint(kind: PrintKind, words: string): PrintRead {
  const parts = words
    .split(kind === "workbook" ? "·" : /[·,]/u)
    .map((p) => p.trim().replace(/^(?:and|with) (?=lines for notes$)/iu, ""))
    .filter((p) => p !== "");
  if (kind === "deck") return deckOf(parts);
  if (kind === "workbook") return workbookOf(parts);
  if (kind === "picture") return pictureOf(parts);
  const other = parts.find((p) => p.toLowerCase() !== "with changes");
  return other !== undefined
    ? notRead("word", other)
    : { ok: true, settings: { kind: "word", withChanges: parts.length > 0 } };
}

/** The settings as words after the file's name, each part after ` · `; "" for the kind's defaults. */
export function printWords(s: PrintSettings): string {
  const parts: string[] = [];
  if (s.kind === "deck") {
    const p = s.pages;
    if (p.as === "notes") parts.push("slides with notes");
    if (p.as === "handout")
      parts.push(`${p.perPage} slides a page${p.lines ? ", lines for notes" : ""}`);
    if (p.as === "handout" && p.paper !== null) parts.push(p.paper);
    if (s.hidden) parts.push("hidden slides too");
  }
  if (s.kind === "workbook" && s.sheets !== null)
    parts.push(`sheets ${s.sheets.map((n) => `"${n}"`).join(", ")}`);
  if (s.kind === "workbook" && s.asSet) parts.push("as set");
  if (s.kind === "word" && s.withChanges) parts.push("with changes");
  if (s.kind === "picture" && s.paper !== null) parts.push(s.paper);
  return parts.map((p) => ` · ${p}`).join("");
}
