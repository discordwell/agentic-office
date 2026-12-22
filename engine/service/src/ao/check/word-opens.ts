// What Word stops at in a file that parses, and that other programs open without a word: a cell that no paragraph ends,
// a row of nothing, a table or bare text in a paragraph, a run outside one, deleted text written as text that stays, an
// alignment or a highlight that is no value of it, a measure as "1,5cm", and a mark of a note or a comment that is not
// there. Word opens none of these. It opens a paragraph in a paragraph and a run
// in a run, and shows none of the inner one's words. Each was tried in Word for Mac 16; what Word opens whole, as a
// table without rows or a measure with a fraction, is no finding, though the format forbids it.
import type { OpenDocument } from "@agentic-office/contracts";
import { packageParts } from "../../core/index.ts";
import { attr, children, nameElements, type Named } from "../../core/wml/index.ts";
import { TOKEN } from "../../core/xml/index.ts";
import { cut, type Finding } from "./things.ts";
import { partStops, refused } from "./word-parts.ts";

const TEXT_PART = /\.wordprocessingml\.(?:document\.main|template\.main|header|footer|footnotes|endnotes|comments|styles|numbering)\+xml$|ms-word\.(?:document|template)\.macroEnabled\.main\+xml$/iu;

/** Around other content, which stands as if they were not there. */
const AROUND = new Set(["w:sdt", "w:sdtContent", "w:customXml", "w:smartTag", "w:ins", "w:del", "w:moveFrom", "w:moveTo", "mc:AlternateContent", "mc:Choice", "mc:Fallback"]);
/** What Word stops at by what each stands in, and how to put it right. */
const REFUSED: Readonly<Record<string, readonly [string, string]>> = {
  "w:tbl w:p": ["a table stands inside a paragraph", "Take it out of the paragraph, to a place after it"],
  "w:t w:p": ["text stands in a paragraph with no run around it", "Put it in a run: <w:r><w:t>"],
  "w:t w:hyperlink": ["text stands in a link with no run around it", "Put it in a run: <w:r><w:t>"],
  "w:r w:body": ["a run of text stands outside a paragraph", "Put it in a paragraph: <w:p><w:r>"],
  "w:r w:tc": ["a run of text stands in a table's cell outside a paragraph", "Put it in a paragraph: <w:p><w:r>"],
};
/** What Word leaves out without a word, by what each stands in. */
const UNSEEN: Readonly<Record<string, string>> = { "w:p w:p": "a paragraph stands inside another", "w:r w:r": "a run of text stands inside another" };
const oneOf = (s: string): ReadonlySet<string> => new Set(s.split(/\s+/u));
/** An element whose w:val is one of some words: those, what another is, and what to write. */
interface Choice {
  readonly takes: ReadonlySet<string>;
  readonly key: string;
  readonly not: string;
  readonly fix: (value: string) => string;
}
/** The values of ECMA-376 Part 1, 17.18.44 (and Part 4, 14.11.2), 17.18.101 and 17.18.40, for which Word takes no other. */
const CHOICES: ReadonlyMap<string, Choice> = new Map([
  // For a paragraph, a table or a numbering level.
  ["w:jc", { takes: oneOf("left center right both start end distribute mediumKashida highKashida lowKashida thaiDistribute numTab"), key: "alignment", not: "is no alignment", fix: () => "Write left, center, right or both (justified)" }],
  ["w:vAlign", { takes: oneOf("top center both bottom"), key: "place in a cell", not: "is no place between top and bottom", fix: () => "Write top, center or bottom" }],
  ["w:highlight", {
    takes: oneOf("black blue cyan green magenta red yellow white darkBlue darkCyan darkGreen darkMagenta darkRed darkYellow darkGray lightGray none"),
    ...{ key: "highlight", not: "is no colour of a highlight" },
    fix: (value: string) => `Write one of its names, as yellow, green, cyan or lightGray, or shade the run in any colour: <w:shd w:val="clear" w:color="auto" w:fill="${/^#?([\da-f]{6})$/iu.exec(value)?.[1]?.toUpperCase() ?? "its six hex digits"}"/>`,
  }],
]);
/** The attributes that hold a length in twentieths of a point, or a number with a unit and a point, as 1.5cm. */
const LENGTHS: ReadonlyMap<string, readonly string[]> = new Map([
  ["w:ind", ["left", "right", "start", "end", "firstLine", "hanging"]],
  ["w:spacing", ["before", "after", "line", "val"]],
  ["w:pgMar", ["top", "right", "bottom", "left", "header", "footer", "gutter"]],
  ["w:pgSz", ["w", "h"]],
  ["w:tab", ["pos"]],
  ["w:cols", ["space"]],
  ["w:col", ["w", "space"]],
  ["w:gridCol", ["w"]],
  ["w:trHeight", ["val"]],
]);
const LENGTH = /^[-+]?\d+(?:\.\d+)?(?:mm|cm|in|pt|pc|pi)$/iu;
/** Twentieths of a point to each unit that a script writes. */
const UNITS: Readonly<Record<string, number>> = { mm: 1440 / 25.4, cm: 1440 / 2.54, in: 1440, '"': 1440, pt: 20, pc: 240, pi: 240, px: 15 };

const kids = (n: Named, i: number): number[] => children(n, i).flatMap((c) => (AROUND.has(n.name[c] ?? "") ? kids(n, c) : [c]));

/** The first words from an element on, those of its fallback forms not among them. */
function wordsFrom(n: Named, from: number, to: number): string {
  const out: string[] = [];
  for (let i = from; i < to && out.join("").length < 80; i++) if (n.name[i] === "w:t") out.push(n.t.source.slice(n.t.start[i + 1] ?? 0, n.t.start[n.t.pair[i] ?? i] ?? 0));
    else if (n.name[i] === "w:p") out.push(" ");
  return cut(out.join("").replace(/&lt;/gu, "<").replace(/&gt;/gu, ">").replace(/&quot;/gu, '"').replace(/&amp;/gu, "&"));
}
const endOf = (n: Named, i: number): number => (n.t.kind[i] === TOKEN.empty ? i + 1 : (n.t.pair[i] ?? i));

/** The element around it that is no mere wrapper. */
function holderOf(n: Named, i: number): number {
  let up = n.t.parent[i] ?? -1;
  while (up >= 0 && AROUND.has(n.name[up] ?? "")) up = n.t.parent[up] ?? -1;
  return up;
}

/** A cell by its table's first words, its row and its place in the row. */
function cellNamed(n: Named, tc: number): string {
  const tr = holderOf(n, tc);
  const tbl = holderOf(n, tr);
  const [row, col] = [kids(n, tbl).filter((k) => n.name[k] === "w:tr").indexOf(tr) + 1, kids(n, tr).filter((k) => n.name[k] === "w:tc").indexOf(tc) + 1];
  const words = wordsFrom(n, tbl, endOf(n, tbl));
  return `${words === "" ? "a table of no words" : `the table that begins "${words}"`}, row ${row}, cell ${col}`;
}

const CELL = "cell";

function cellStops(n: Named, tc: number): Finding[] {
  const last = children(n, tc).findLast((c) => ["w:p", "w:tbl", "w:sdt", "w:customXml", "w:altChunk", "mc:AlternateContent"].includes(n.name[c] ?? ""));
  if (last !== undefined && n.name[last] !== "w:tbl") return [];
  const seen = last === undefined ? "that cell holds no paragraph" : "that cell ends in a table, with no paragraph after it";
  return [refused(CELL, cellNamed(n, tc), seen, "Put a paragraph last in the cell, an empty one if it is to say nothing (python-docx: cell.add_paragraph())")];
}

const holding = (words: string): string => (words === "" ? "the file's text" : `"${words}"`);
const saying = (n: Named, i: number): string => (i < 0 ? "" : wordsFrom(n, i, endOf(n, i)));

function placeStops(n: Named, i: number, name: string): Finding[] {
  const up = holderOf(n, i);
  const place = `${name} ${n.name[up] ?? ""}`;
  const own = saying(n, i);
  const [seen, fix] = REFUSED[place] ?? [];
  if (seen !== undefined && fix !== undefined) return [refused(place, holding(own || saying(n, up)), seen, fix)];
  const inner = UNSEEN[place];
  if (inner === undefined || own.trim() === "") return [];
  return [{ key: `unseen in Word ${place}`, at: holding(own), seen: `Word opens the file and shows none of these words: ${inner}`, fix: "Take it out of the other, to a place after it", rank: 0 }];
}

function rowStops(n: Named, tr: number): Finding[] {
  if (kids(n, tr).some((k) => n.name[k] === "w:tc")) return [];
  return [refused("row", holding(saying(n, holderOf(n, tr))), "a table's row has no cell", "Give the row its cells, or take it out")];
}

/** The words of the paragraph, cell or table an element is set on, or the style's name. */
function setOn(n: Named, i: number): string {
  for (let up = i; up >= 0; up = n.t.parent[up] ?? -1) {
    if (n.name[up] === "w:style") return attr(n, up, "w", "styleId") ?? "";
    const said = ["w:p", "w:tc", "w:tbl"].includes(n.name[up] ?? "") ? saying(n, up) : "";
    if (said.trim() !== "") return said;
  }
  return "";
}

function valueStops(n: Named, i: number, name: string): Finding[] {
  const choice = CHOICES.get(name);
  const value = attr(n, i, "w", "val");
  if (choice === undefined || value === undefined || value === null || choice.takes.has(value)) return [];
  return [refused(choice.key, holding(setOn(n, i)), `<${name} w:val="${cut(value)}"/> ${choice.not}`, choice.fix(value))];
}

/** A length with a comma, a space or a sign that no unit is, as "1,5cm" or "20px". */
function lengthStops(n: Named, i: number, name: string): Finding[] {
  return (LENGTHS.get(name) ?? []).flatMap((a) => {
    const value = attr(n, i, "w", a) ?? "";
    const [, number, unit] = /^([-+]?\d[\d.,]*)\s*([a-z"%]+)$/iu.exec(value) ?? [];
    if (number === undefined || unit === undefined || LENGTH.test(value)) return [];
    const twips = Math.round(Number(number.replace(",", ".")) * (UNITS[unit.toLowerCase()] ?? Number.NaN));
    return [refused("length", holding(setOn(n, i)), `w:${a}="${cut(value)}" on <${name}> is no length`, `Write it as a whole number of twentieths of a point${Number.isNaN(twips) ? "" : `: ${twips}`}`)];
  });
}

/** Text that a recorded deletion takes out, written as text that stays. */
function deletedStops(n: Named, i: number, name: string): Finding[] {
  if (name !== "w:t") return [];
  let up = n.t.parent[i] ?? -1;
  while (up >= 0 && !["w:p", "w:del", "w:ins", "w:moveFrom", "w:moveTo"].includes(n.name[up] ?? "")) up = n.t.parent[up] ?? -1;
  return n.name[up] === "w:del" ? [refused("deleted text", holding(saying(n, i)), "text that a tracked deletion takes out stands in <w:t>", "Write it in <w:delText>")] : [];
}

/** The marks of notes and comments, each with the element that holds what it leads to. */
const LED: ReadonlyMap<string, readonly [string, string]> = new Map([
  ["w:commentReference", ["w:comment", "comment"]],
  ["w:footnoteReference", ["w:footnote", "footnote"]],
  ["w:endnoteReference", ["w:endnote", "endnote"]],
]);

/** A mark of a note or a comment that the file does not hold. `held`: "w:comment 3" for each it holds. */
function loose(n: Named, i: number, name: string, held: ReadonlySet<string>): Finding[] {
  const [element, called] = LED.get(name) ?? [];
  if (element === undefined || held.has(`${element} ${attr(n, i, "w", "id") ?? ""}`)) return [];
  let p = i;
  while (p >= 0 && n.name[p] !== "w:p") p = n.t.parent[p] ?? -1;
  return [refused(`loose ${name}`, holding(saying(n, p)), `the mark of a ${called} stands there, and the file holds no such ${called}`, `Write the ${called}, or take its mark out`)];
}

function textStops(n: Named, held: ReadonlySet<string>): Finding[] {
  const out: Finding[] = [];
  for (let i = 0; i < n.t.count; i++) {
    const name = n.name[i] ?? "";
    if (name === "") continue;
    if (name === "w:tc") out.push(...cellStops(n, i));
    if (name === "w:tr") out.push(...rowStops(n, i));
    out.push(...valueStops(n, i, name), ...lengthStops(n, i, name), ...deletedStops(n, i, name), ...placeStops(n, i, name), ...loose(n, i, name, held));
  }
  return out;
}

/** What Word stops at in the file, each cell by itself first; each kind of the others once. */
export function wordStops(doc: OpenDocument): Finding[] {
  const parts = packageParts(doc).flatMap((p) => (p.xml === null || !TEXT_PART.test(p.contentType ?? "") ? [] : [nameElements(p.xml.tokens)]));
  const notes = new Set([...LED.values()].map(([element]) => element));
  const held = new Set(parts.flatMap((n) => n.name.flatMap((name, i) => (notes.has(name) ? [`${name} ${attr(n, i, "w", "id") ?? ""}`] : []))));
  const all = parts.flatMap((n) => textStops(n, held));
  const cells = all.filter((f) => f.key === `stops Word ${CELL}`);
  const others = [...Map.groupBy(all.filter((f) => !cells.includes(f)), (f) => f.key).values()].flatMap(([first, ...more]) =>
    first === undefined ? [] : [more.length === 0 ? first : { ...first, at: `${first.at} and ${more.length} more place${more.length === 1 ? "" : "s"}` }],
  );
  return [...cells, ...others, ...partStops(doc)];
}
