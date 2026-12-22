// What Word stops at in a file that parses, and that other programs open without a word. A table's cell ends with a
// paragraph, so one that holds none, or whose last thing is a table, keeps Word from opening the file at all
// (ECMA-376 Part 1, 17.4.65). Text outside its own places, as a paragraph in a paragraph, a row or a table of nothing,
// a mark of a note
// that is not there and a measure with a fraction are against the format too: Word may call the file damaged or leave them out.
import type { OpenDocument } from "@agentic-office/contracts";
import { packageParts } from "../../core/index.ts";
import { attr, children, nameElements, type Named } from "../../core/wml/index.ts";
import { attributesOf, TOKEN } from "../../core/xml/index.ts";
import { cut, type Finding } from "./things.ts";

const TEXT_PART = /\.wordprocessingml\.(?:document\.main|template\.main|header|footer|footnotes|endnotes|comments|styles|numbering)\+xml$|ms-word\.(?:document|template)\.macroEnabled\.main\+xml$/iu;

/** Around other content, which stands as if they were not there. */
const AROUND = new Set(["w:sdt", "w:sdtContent", "w:customXml", "w:smartTag", "w:ins", "w:del", "w:moveFrom", "w:moveTo", "mc:AlternateContent", "mc:Choice", "mc:Fallback"]);
const STORIES = ["w:body", "w:hdr", "w:ftr", "w:footnote", "w:endnote", "w:comment", "w:txbxContent", "w:tc", "w:docPartBody"];
/** What each may stand in, and its name for a person. */
const IN: ReadonlyMap<string, { readonly called: string; readonly may: ReadonlySet<string> }> = new Map([
  ["w:p", { called: "a paragraph", may: new Set(STORIES) }],
  ["w:tbl", { called: "a table", may: new Set(STORIES) }],
  ["w:tr", { called: "a table's row", may: new Set(["w:tbl"]) }],
  ["w:tc", { called: "a table's cell", may: new Set(["w:tr"]) }],
  ["w:r", { called: "a run of text", may: new Set(["w:p", "w:hyperlink", "w:fldSimple", "w:dir", "w:bdo", "w:rt", "w:rubyBase"]) }],
  ["w:t", { called: "text with no run around it (<w:t>)", may: new Set(["w:r", "m:r"]) }],
]);
const PLACE: Readonly<Record<string, string>> = {
  ...{ "w:p": "a paragraph", "w:tbl": "a table, outside its rows", "w:tr": "a table's row, outside its cells", "w:tc": "a table's cell, outside a paragraph", "w:r": "a run of text" },
  ...{ "w:body": "the text, outside a paragraph", "w:hyperlink": "a link", "w:pPr": "a paragraph's settings", "w:rPr": "a run's settings" },
};
/** Elements whose measures are whole numbers, and wp's and a's sizes. */
const WHOLE = new Set(["w:sz", "w:szCs", "w:spacing", "w:ind", "w:gridCol", "w:tcW", "w:tblW", "w:tblInd", "w:trHeight", "w:pgSz", "w:pgMar", "w:tab", "w:top", "w:bottom", "w:left", "w:right", "w:start", "w:end", "w:kern", "w:position", "wp:extent", "a:ext", "a:off"]);
const FRACTION = /^\s*-?\d*\.\d+\s*$/u;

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

function cellStops(n: Named, tc: number): Finding[] {
  const last = children(n, tc).findLast((c) => ["w:p", "w:tbl", "w:sdt", "w:customXml", "w:altChunk", "mc:AlternateContent"].includes(n.name[c] ?? ""));
  if (last !== undefined && n.name[last] !== "w:tbl") return [];
  const seen = last === undefined ? "that cell holds no paragraph" : "that cell ends in a table, with no paragraph after it";
  return [{ key: "stops Word cell", at: cellNamed(n, tc), seen: `Word does not open this file, though other programs do: ${seen}`, fix: `Put a paragraph last in the cell, an empty one if it is to say nothing (python-docx: cell.add_paragraph())`, rank: 0 }];
}

const damaged = (key: string, at: string, seen: string, fix: string): Finding => ({ key: `damaged ${key}`, at, seen: `${seen}: Word may call the file damaged or leave it out`, fix, rank: 0 });
const holding = (words: string): string => (words === "" ? "the file's text" : `"${words}"`);

function placeStops(n: Named, i: number, name: string): Finding[] {
  const known = IN.get(name);
  const up = known === undefined ? -1 : holderOf(n, i);
  if (known === undefined || up < 0) return [];
  const around = n.name[up] ?? "";
  if (known.may.has(around) || !around.startsWith("w:")) return [];
  const words = holding(wordsFrom(n, i, endOf(n, i)) || wordsFrom(n, up, endOf(n, up)));
  return [damaged(`place ${name} ${around}`, words, `${known.called} stands inside ${PLACE[around] ?? around}`, name === "w:t" ? "Put it in a run: <w:r><w:t>" : "Take it out of there, to a place of its own")];
}

function emptyStops(n: Named, i: number, name: string): Finding[] {
  const [part, called] = name === "w:tr" ? ["w:tc", "a table's row has no cell"] : ["w:tr", "a table has no row"];
  if (kids(n, i).some((k) => n.name[k] === part)) return [];
  const table = name === "w:tr" ? holderOf(n, i) : i;
  return [damaged(`empty ${name}`, table < 0 ? "a table" : holding(wordsFrom(n, table, endOf(n, table))), called, name === "w:tr" ? "Give the row its cells, or take it out" : "Take the table out")];
}

function fractions(n: Named, i: number, name: string): Finding[] {
  const a = attributesOf(n.t, i).find((x) => FRACTION.test(x.raw));
  if (a === undefined) return [];
  let up = i;
  while (up >= 0 && !["w:p", "w:tbl", "w:style"].includes(n.name[up] ?? "")) up = n.t.parent[up] ?? -1;
  const words = up < 0 ? "" : n.name[up] === "w:style" ? (attr(n, up, "w", "styleId") ?? "") : wordsFrom(n, up, endOf(n, up));
  return [damaged(`fraction ${name}`, holding(words), `<${name} ${a.name}="${a.raw}"> has a fraction where only a whole number may stand`, "Round it, and each other such number the script writes")];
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
  return [damaged(`loose ${name}`, holding(p < 0 ? "" : wordsFrom(n, p, endOf(n, p))), `the mark of a ${called} stands there, and the file holds no such ${called}`, `Write the ${called}, or take its mark out`)];
}

function partStops(n: Named, held: ReadonlySet<string>): Finding[] {
  const out: Finding[] = [];
  for (let i = 0; i < n.t.count; i++) {
    const name = n.name[i] ?? "";
    if (name === "") continue;
    if (name === "w:tc") out.push(...cellStops(n, i));
    if (name === "w:tr" || name === "w:tbl") out.push(...emptyStops(n, i, name));
    if (WHOLE.has(name)) out.push(...fractions(n, i, name));
    out.push(...placeStops(n, i, name), ...loose(n, i, name, held));
  }
  return out;
}

/** What Word stops at in the file, the cells it does not open the file for first; each kind of the others once. */
export function wordStops(doc: OpenDocument): Finding[] {
  const parts = packageParts(doc).flatMap((p) => (p.xml === null || !TEXT_PART.test(p.contentType ?? "") ? [] : [nameElements(p.xml.tokens)]));
  const notes = new Set([...LED.values()].map(([element]) => element));
  const held = new Set(parts.flatMap((n) => n.name.flatMap((name, i) => (notes.has(name) ? [`${name} ${attr(n, i, "w", "id") ?? ""}`] : []))));
  const all = parts.flatMap((n) => partStops(n, held));
  const cells = all.filter((f) => f.key === "stops Word cell");
  const others = [...Map.groupBy(all.filter((f) => f.key !== "stops Word cell"), (f) => f.key).values()].flatMap(([first, ...more]) =>
    first === undefined ? [] : [more.length === 0 ? first : { ...first, at: `${first.at} and ${more.length} more place${more.length === 1 ? "" : "s"}` }],
  );
  return [...cells, ...others];
}
