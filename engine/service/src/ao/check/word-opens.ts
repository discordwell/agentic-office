// What Word stops at in a file that parses, and that other programs open without a word: a cell that no paragraph ends,
// a row of nothing, a table or bare text in a paragraph, a run outside one, an alignment that is no value of it, and a
// mark of a note or a comment that is not there. Word opens none of these. It opens a paragraph in a paragraph and a run
// in a run, and shows none of the inner one's words. Each was tried in Word for Mac 16; what Word opens whole, as a
// table without rows or a measure with a fraction, is no finding, though the format forbids it.
import type { OpenDocument } from "@agentic-office/contracts";
import { packageParts } from "../../core/index.ts";
import { attr, children, nameElements, type Named } from "../../core/wml/index.ts";
import { TOKEN } from "../../core/xml/index.ts";
import { cut, type Finding } from "./things.ts";

const TEXT_PART = /\.wordprocessingml\.(?:document\.main|template\.main|header|footer|footnotes|endnotes|comments|styles|numbering)\+xml$|ms-word\.(?:document|template)\.macroEnabled\.main\+xml$/iu;

/** Around other content, which stands as if they were not there. */
const AROUND = new Set(["w:sdt", "w:sdtContent", "w:customXml", "w:smartTag", "w:ins", "w:del", "w:moveFrom", "w:moveTo", "mc:AlternateContent", "mc:Choice", "mc:Fallback"]);
/** What Word stops at by what each stands in, and how to put it right. */
const REFUSED: Readonly<Record<string, readonly [string, string]>> = {
  "w:tbl w:p": ["a table stands inside a paragraph", "Take it out of the paragraph, to a place after it"],
  "w:t w:p": ["text stands in a paragraph with no run around it", "Put it in a run: <w:r><w:t>"],
  "w:r w:body": ["a run of text stands outside a paragraph", "Put it in a paragraph: <w:p><w:r>"],
};
/** What Word leaves out without a word, by what each stands in. */
const UNSEEN: Readonly<Record<string, string>> = { "w:p w:p": "a paragraph stands inside another", "w:r w:r": "a run of text stands inside another" };
/** The values w:jc takes, for a paragraph, a table or a numbering level (ECMA-376 Part 1, 17.18.44; Part 4, 14.11.2). */
const ALIGNED = new Set(["left", "center", "right", "both", "start", "end", "distribute", "mediumKashida", "highKashida", "lowKashida", "thaiDistribute", "numTab"]);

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
const refused = (key: string, at: string, seen: string, fix: string): Finding => ({ key: `stops Word ${key}`, at, seen: `Word does not open this file as it is: ${seen}`, fix, rank: 0 });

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
  const words = saying(n, i);
  const [seen, fix] = REFUSED[place] ?? [];
  if (seen !== undefined && fix !== undefined) return [refused(place, holding(words || saying(n, up)), seen, fix)];
  const inner = UNSEEN[place];
  if (inner === undefined || words.trim() === "") return [];
  return [{ key: `unseen in Word ${place}`, at: holding(words), seen: `Word opens the file and shows none of these words: ${inner}`, fix: "Take it out of the other, to a place after it", rank: 0 }];
}

function rowStops(n: Named, tr: number): Finding[] {
  if (kids(n, tr).some((k) => n.name[k] === "w:tc")) return [];
  return [refused("row", holding(saying(n, holderOf(n, tr))), "a table's row has no cell", "Give the row its cells, or take it out")];
}

function alignStops(n: Named, i: number): Finding[] {
  const value = attr(n, i, "w", "val");
  if (value === undefined || value === null || ALIGNED.has(value)) return [];
  let up = i;
  while (up >= 0 && !["w:p", "w:tbl", "w:style"].includes(n.name[up] ?? "")) up = n.t.parent[up] ?? -1;
  const words = n.name[up] === "w:style" ? (attr(n, up, "w", "styleId") ?? "") : saying(n, up);
  return [refused("alignment", holding(words), `<w:jc w:val="${cut(value)}"/> is no alignment`, "Write left, center, right or both (justified)")];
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

function partStops(n: Named, held: ReadonlySet<string>): Finding[] {
  const out: Finding[] = [];
  for (let i = 0; i < n.t.count; i++) {
    const name = n.name[i] ?? "";
    if (name === "") continue;
    if (name === "w:tc") out.push(...cellStops(n, i));
    if (name === "w:tr") out.push(...rowStops(n, i));
    if (name === "w:jc") out.push(...alignStops(n, i));
    out.push(...placeStops(n, i, name), ...loose(n, i, name, held));
  }
  return out;
}

/** What Word stops at in the file, each cell by itself first; each kind of the others once. */
export function wordStops(doc: OpenDocument): Finding[] {
  const parts = packageParts(doc).flatMap((p) => (p.xml === null || !TEXT_PART.test(p.contentType ?? "") ? [] : [nameElements(p.xml.tokens)]));
  const notes = new Set([...LED.values()].map(([element]) => element));
  const held = new Set(parts.flatMap((n) => n.name.flatMap((name, i) => (notes.has(name) ? [`${name} ${attr(n, i, "w", "id") ?? ""}`] : []))));
  const all = parts.flatMap((n) => partStops(n, held));
  const cells = all.filter((f) => f.key === `stops Word ${CELL}`);
  const others = [...Map.groupBy(all.filter((f) => !cells.includes(f)), (f) => f.key).values()].flatMap(([first, ...more]) =>
    first === undefined ? [] : [more.length === 0 ? first : { ...first, at: `${first.at} and ${more.length} more place${more.length === 1 ? "" : "s"}` }],
  );
  return [...cells, ...others];
}
