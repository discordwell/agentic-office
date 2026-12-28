// What a receipt says of a Word file, workbook or deck drawn as pages: what its pages hold in a reader's words, what
// was left out and how to take it in, and what drew it, with each face drawn with another.
import type { Brought } from "@agentic-office/service/ao/pdf";
import type { DeckDrawn, Drawn, KindDrawn, Lacking, SheetPages, WordDrawn, WorkbookDrawn } from "@agentic-office/service/print";
import { and } from "@agentic-office/service/ao";
import { notInPdf } from "../blank-equations.ts";
import { picturesWhat, pixelsSaid } from "./picture-receipt.ts";

const plural = (n: number, one: string, many = `${one}s`): string =>
  `${n} ${n === 1 ? one : many}`;

const quoted = (names: readonly string[]): string => and(names.map((n) => JSON.stringify(n)));

const PROGRAM = { deck: "PowerPoint", workbook: "Excel", word: "Word" } as const;

/** What the pages of a drawn file hold: `the 6 slides of "talk.pptx", 3 to a page, 9 ruled lines beside each`. */
export function drawnWhat(name: string, d: Drawn): string {
  const f = d.facts;
  if (f.kind === "deck") return deckWhat(name, f);
  if (f.kind === "picture") return picturesWhat([{ name, pages: d.pages }]);
  return f.kind === "workbook" ? sheetsWhat(name, f) : wordWhat(name, f);
}

function deckWhat(name: string, f: DeckDrawn): string {
  const n = f.hiddenDrawn ? f.slides : f.slides - f.hidden.length;
  const of = `the ${n === 1 ? "slide" : `${n} slides`} of "${name}"`;
  const p = f.pages;
  if (p.as === "slides") return `${of}, one a page at the slide's size`;
  if (p.as === "notes") return `${of}, ${n === 1 ? "" : "each "}a page with its speaker notes under it`;
  const rules =
    f.rules === null ? "" : `, ${plural(f.rules.each, "ruled line")} ${f.rules.at} each`;
  return `${of}, ${p.perPage} to a page${rules}`;
}

/** `the 3 sheets of "budget.xlsx" in tab order: "Summary" 1 page, "Monthly" 2 pages and "Notes" 1 page`. */
function sheetsWhat(name: string, f: WorkbookDrawn): string {
  const n = f.sheets.length;
  const of = f.picked
    ? `the ${n === 1 ? "sheet" : "sheets"} asked of "${name}"`
    : `the ${n === 1 ? "sheet" : `${n} sheets`} of "${name}"`;
  const each = f.sheets.map((s) =>
    s.pages === null ? JSON.stringify(s.name) : `${JSON.stringify(s.name)} ${plural(s.pages, "page")}`,
  );
  return `${of}${n === 1 ? "" : " in tab order"}: ${and(each)}`;
}

/** The changes a Word file holds, "2 tracked changes (1 insertion and 1 deletion)"; null for none. */
function changesSaid(f: WordDrawn): string | null {
  const r = f.review;
  if (r === null) return null;
  const kinds: [number, string][] = [
    [r.insertions, "insertion"],
    [r.deletions, "deletion"],
    [r.moves, "move"],
    [r.formats, "format change"],
  ];
  const all = kinds.reduce((n, [k]) => n + k, 0);
  if (all === 0) return null;
  const each = kinds.filter(([k]) => k > 0).map(([k, what]) => plural(k, what));
  return `${plural(all, "tracked change")}${each.length > 1 ? ` (${and(each)})` : ""}`;
}

/** "1 comment and 2 replies"; null for none. */
function commentsSaid(f: WordDrawn): string | null {
  const r = f.review;
  if (r === null || r.comments + r.replies === 0) return null;
  return r.replies === 0 ? plural(r.comments, "comment") : `${plural(r.comments, "comment")} and ${plural(r.replies, "reply", "replies")}`;
}

/** `"report.docx" as it prints, its 2 tracked changes shown as accepted and its comment not drawn`. */
function wordWhat(name: string, f: WordDrawn): string {
  const changes = changesSaid(f);
  const comments = commentsSaid(f);
  if (f.review !== null && changes === null && comments === null)
    return `"${name}" as it prints; it holds no tracked change or comment`;
  const not = comments === null ? "" : `its ${comments} not drawn`;
  if (f.withChanges && changes !== null)
    return `"${name}" with its ${changes} marked${not === "" ? "" : ` and ${not}`}`;
  const told = [...(changes === null ? [] : [`its ${changes} shown as accepted`]), ...(not === "" ? [] : [not])];
  return `"${name}" as it prints${told.length === 0 ? "" : `, ${and(told)}`}`;
}

function wordLines(f: WordDrawn): string[] {
  const marked = f.withChanges
    ? "Marked as LibreOffice marks a change: an insertion underlined, a deletion struck through, in colour, a bar beside each changed line."
    : "Accepted as Word prints the final document; `· with changes` after its name draws them marked.";
  const comment = f.withChanges
    ? "No comment is drawn: LibreOffice here draws no comment balloon."
    : "No comment is drawn, as Word prints the final document.";
  return [...(changesSaid(f) === null ? [] : [marked]), ...(commentsSaid(f) === null ? [] : [comment])];
}

/** A handout's paper, or a lone picture's: "Letter portrait". */
export function paperOf(d: Drawn): string | null {
  const f = d.facts;
  if (f.kind === "deck") return f.paper === null ? null : `${f.paper} portrait`;
  const [page, ...more] = f.kind === "picture" ? f.pages : [];
  return page === undefined || more.length > 0 ? null : `${page.paper} ${page.landscape ? "landscape" : "portrait"}`;
}

/** What else a reader of the receipt must know of the drawing, a line each; pictures are told together (picture-receipt.ts). */
export function drawnLines(name: string, d: Drawn, env: NodeJS.ProcessEnv): string[] {
  const f = d.facts;
  if (f.kind === "picture") return [];
  const own =
    f.kind === "deck" ? deckLines(name, f) : f.kind === "workbook" ? sheetLines(name, f) : wordLines(f);
  const blank = f.kind === "word" ? notInPdf(name, f.equations, env) : [];
  return [...blank, ...lackLines(name, f.lacks), ...own, drawnBy(d.producer, f)];
}

function deckLines(name: string, f: DeckDrawn): string[] {
  const hidden = f.hidden;
  const slides = (xs: readonly number[]): string => `${xs.length === 1 ? "slide" : "slides"} ${and(xs)}`;
  const kept =
    hidden.length === 0
      ? []
      : f.hiddenDrawn
        ? [`Drawn as asked: the hidden ${slides(hidden)} of "${name}".`]
        : [
            `Left out: the hidden ${slides(hidden)} of "${name}" (\`· hidden slides too\` after its name takes ${hidden.length === 1 ? "it" : "them"} in).`,
          ];
  const asked = f.pages.as === "handout" ? f.pages.paper : null;
  const paper =
    f.paper === null || asked !== null
      ? []
      : [
          `Paper: ${f.paper}, ${f.language === null ? "as the deck marks no language" : `by the deck's language, ${f.language}`}; \`· ${f.paper === "A4" ? "Letter" : "A4"}\` gives ${f.paper === "A4" ? "Letter" : "A4"}.`,
        ];
  return [...kept, ...notesLines(f), ...paper];
}

/** Which slides' speaker notes go on past their page, and which are drawn smaller to stay on it. */
function notesLines(f: DeckDrawn): string[] {
  const of = (xs: readonly number[]): string => `${xs.length === 1 ? "slide" : "slides"} ${and(xs)}`;
  const on = [...new Set(f.numbers.filter((n, i) => f.pages.as === "notes" && f.numbers[i - 1] === n))];
  const extra = f.numbers.length - new Set(f.numbers).size;
  const pages = extra === 1 ? "a page of its own, right after the slide's" : `${extra} pages of their own, each right after its slide's`;
  return [
    ...(on.length === 0
      ? []
      : [
          `Notes too long for the room under the slide: those of ${of(on)} run on to ${pages}, headed by the slide's number and title.`,
        ]),
    ...(f.smaller.length === 0
      ? []
      : [
          `Notes drawn a little smaller to fit under the slide: ${and(f.smaller.map((s) => `slide ${s.slide}'s at ${Math.round(s.pt * 10) / 10} pt`))}.`,
        ]),
  ];
}

/** What the source holds and the PDF lacks: the places, each by the first word lacking. */
function lackLines(name: string, lacks: readonly Lacking[]): string[] {
  if (lacks.length === 0) return [];
  const told = lacks.slice(0, TOLD).map((l) => `${l.where}, the first "${(l.words[0] ?? "").slice(0, 40)}"`);
  const more = lacks.length > TOLD ? `; and ${lacks.length - TOLD} more` : "";
  return [`Not in the PDF: some words of "${name}": ${told.join("; ")}${more}.`];
}
/** Places of missing words named one by one; past these, counted. */
const TOLD = 6;

/** "C3, C4, C9 and 12 more". */
const cellsSaid = (cells: readonly string[]): string =>
  cells.length <= 4 ? and(cells) : `${cells.slice(0, 3).join(", ")} and ${cells.length - 3} more`;

/** The cells drawn as an error the file does not store, those drawn as ###, and the columns made wider against it. */
function wrongLines(f: WorkbookDrawn): string[] {
  const narrow = f.wrong.filter((w) => /^#+$/u.test(w.mark));
  const errors = f.wrong.filter((w) => !narrow.includes(w)).map((w) => `${w.mark} in ${cellsSaid(w.cells)} of "${w.sheet}"`);
  const hashes = narrow.map((w) => `${cellsSaid(w.cells)} of "${w.sheet}"`);
  const wider = f.wider.map((w) => `${and(w.columns)} of "${w.sheet}"`);
  return [
    ...(errors.length === 0
      ? []
      : [
          `Drawn as an error where the file stores no such value: ${errors.join("; ")}, as LibreOffice worked them out. Once Excel has opened and saved the workbook, Excel's values are drawn.`,
        ]),
    ...(hashes.length === 0
      ? []
      : [`Drawn as ###, a number wider than its column: ${hashes.join("; ")}. Wider columns in the workbook show them.`]),
    ...(wider.length === 0
      ? []
      : [`Columns drawn wider than the file sets them, so that their numbers show: ${wider.join("; ")}.`]),
  ];
}

/** The least size that reads on paper, in points; where the drawing's words were not read, the percent it goes by. */
const READS_PT = 7;
const READS_PERCENT = 60;
const tooSmall = (s: SheetPages): boolean =>
  s.pt === null ? s.fitted !== null && s.fitted < READS_PERCENT : s.pt < READS_PT;
const sizeSaid = (s: SheetPages): string =>
  `${s.pt === null ? "its words" : `most of its words at ${Math.round(s.pt * 10) / 10} pt`}, too small to read on paper`;

function sheetLines(name: string, f: WorkbookDrawn): string[] {
  const fitted = f.sheets.flatMap((s) =>
    s.fitted === null ? [] : [`"${s.name}" to about ${s.fitted}%${tooSmall(s) ? `, ${sizeSaid(s)}` : ""}`],
  );
  const scaled =
    fitted.length === 0
      ? []
      : [
          `Scaled to one page wide, as ${fitted.length === 1 ? "its" : "their"} columns run past the page: ${fitted.join("; ")} (\`· as set\` keeps the file's own scale and page breaks).`,
        ];
  const own = f.sheets.filter((s) => s.fitted === null && tooSmall(s));
  const small =
    own.length === 0
      ? []
      : [`As the file sets ${own.length === 1 ? "it" : "them"}: ${own.map((s) => `"${s.name}" has ${sizeSaid(s)}`).join("; ")}.`];
  const example = [...f.sheets.map((s) => s.name), f.hidden[0] ?? ""].map((n) => JSON.stringify(n)).join(", ");
  const hidden =
    f.hidden.length === 0
      ? []
      : [
          `Left out: the hidden ${f.hidden.length === 1 ? "sheet" : "sheets"} ${quoted(f.hidden)} of "${name}" (\`· sheets ${example}\` after its name draws the sheets named, a hidden one too).`,
        ];
  const empty =
    f.empty.length === 0
      ? []
      : [`No page: ${quoted(f.empty)} ${f.empty.length === 1 ? "holds" : "hold"} nothing to print.`];
  const unstored = f.unstored.map(
    (u) =>
      `"${u.sheet}" stores no value for ${plural(u.cells.length, "formula")} (${cellsSaid(u.cells)}): LibreOffice worked ${u.cells.length === 1 ? "it" : "them"} out.`,
  );
  return [...wrongLines(f), ...scaled, ...small, ...hidden, ...empty, ...unstored];
}

/** "Drawn by LibreOffice 24.2, not PowerPoint: Calibri drawn with Carlito (same widths)." */
function drawnBy(producer: string | null, f: KindDrawn): string {
  const by = `Drawn by ${producer ?? "the converter"}, not ${PROGRAM[f.kind]}`;
  const faces = f.faces.map((s) =>
    s.sameWidths
      ? `${s.named} drawn with ${s.drawnWith} (same widths)`
      : `"${s.named}" is not installed here, drawn with ${s.drawnWith}, so its lines may end elsewhere`,
  );
  return faces.length === 0 ? `${by}.` : `${by}: ${faces.join("; ")}.`;
}

/** "slides 4-6", "slides 3, 5 and 6", "slide 2". */
function slidesSaid(xs: readonly number[]): string {
  if (xs.length === 1) return `slide ${xs[0] ?? ""}`;
  const run = xs.every((x, i) => i === 0 || x === (xs[i - 1] ?? 0) + 1);
  return run ? `slides ${xs[0] ?? ""}-${xs.at(-1) ?? ""}` : `slides ${and(xs)}`;
}

/** What each page of a drawn file holds of it, for page-order.md's `from` lines. */
export function drawnFrom(name: string, d: Drawn): Brought[] {
  const f = d.facts;
  if (f.kind === "workbook") return sheetsFrom(name, f, d.pages);
  if (f.kind === "picture") return f.pages.map((p, k) => ({ file: name, page: k + 1, what: pixelsSaid(f, p, k + 1) }));
  if (f.kind === "word") return Array.from({ length: d.pages }, (_, k) => ({ file: name, page: k + 1 }));
  const p = f.pages;
  const per = p.as === "handout" ? p.perPage : 1;
  if (p.as === "notes" && f.numbers.length === d.pages)
    return f.numbers.map((n, k) => {
      const what = f.numbers[k - 1] === n ? `slide ${n}'s notes going on` : `slide ${n} with notes`;
      return { file: name, page: k + 1, what };
    });
  return Array.from({ length: d.pages }, (_, k) => {
    const on = f.numbers.slice(k * per, (k + 1) * per);
    const what = on.length === 0 ? `page ${k + 1}` : `${slidesSaid(on)}${p.as === "notes" ? " with notes" : ""}`;
    return { file: name, page: k + 1, what };
  });
}

/** `sheet "Monthly" page 2` for each page, or `page 5` where the drawing marks no sheet's pages. */
function sheetsFrom(name: string, f: WorkbookDrawn, pages: number): Brought[] {
  const each = f.sheets.flatMap((s) =>
    Array.from({ length: s.pages ?? 0 }, (_, k) =>
      s.pages === 1 ? `sheet "${s.name}"` : `sheet "${s.name}" page ${k + 1}`,
    ),
  );
  return Array.from({ length: pages }, (_, k) => ({
    file: name,
    page: k + 1,
    what: each[k] ?? `page ${k + 1}`,
  }));
}
