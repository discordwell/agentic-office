// What a file names and does not hold, where a reader misses it: a picture or a chart whose place stays
// empty, a link that leads nowhere, notes, a table or a sheet that is not there. What nobody would see gone, as a
// printer's settings, is not said.
import type { OpenDocument } from "@agentic-office/contracts";
import type { PartName } from "@agentic-office/types";
import { attribute, attributesOf, isElement, localName, packagePart, partXml, prefixOf, relationshipsOf, resolvePrefix, tagName, textContent, type XmlTokens } from "../../core/index.ts";
import { tokenAt } from "../../core/xml/access.ts";
import { cut, some, type Finding } from "./things.ts";

type Kind = "picture" | "chart" | "diagram" | "film" | "link" | "drawing" | "table" | "figures" | "sheet" | "notes";
interface Lost {
  readonly kind: Kind;
  readonly home: string;
  /** What it is called in a line, quoted; "" for what has no name. */
  readonly name: string;
}
/** The parts of a file that a line can name, each with its name; what only they lead to is named as they are. */
export interface Homes {
  readonly doc: OpenDocument;
  readonly homes: ReadonlyMap<PartName, string>;
}

const BY_TAG: ReadonlyMap<string, Kind> = new Map([
  ["blip", "picture"],
  ["imagedata", "picture"],
  ["chart", "chart"],
  ["relIds", "diagram"],
  ["videoFile", "film"],
  ["hlinkClick", "link"],
  ["hyperlink", "link"],
  ["drawing", "drawing"],
  ["tablePart", "table"],
  ["externalData", "figures"],
  ["sheet", "sheet"],
]);
/** The relationships that lead to what each kind is, by the last word of their type; one that leads to another of these parts is none. */
const LEADS: Readonly<Record<Exclude<Kind, "notes">, RegExp>> = {
  picture: /^image$/u,
  chart: /^chart(?:Ex)?$/u,
  diagram: /^diagram/u,
  film: /^(?:video|audio|media)$/u,
  link: /^(?:hyperlink|slide)$/u,
  drawing: /^drawing$/u,
  table: /^table$/u,
  figures: /^(?:package|oleObject)$/u,
  sheet: /sheet$/iu,
};
const PART = /^(?:image|chart(?:Ex)?|slide|slideLayout|slideMaster|notesSlide|notesMaster|comments|theme|styles|settings|webSettings|fontTable|numbering|header|footer|footnotes|endnotes|drawing|vmlDrawing|table|package|oleObject|hyperlink|video|audio|media|diagram\w+)$/u;
const REL = /\/officeDocument(?:\/2006)?\/relationships$/u;
const NAMED = /\s[\w.-]+:(?:id|embed|link|dm)\s*=\s*"([^"]+)"/gu;
/** What a click does that needs no target of its own, as to go to the next slide. */
const BY_ITSELF = /hlinkshowjump|macro|noaction|media|ole/u;
const FRAMES: ReadonlySet<string> = new Set(["pic", "sp", "graphicFrame", "cxnSp", "inline", "anchor"]);
const QUOTED = 32;

const tagOf = (t: XmlTokens, i: number): string => localName(tagName(t, i));
const quoted = (words: string): string => (words.trim() === "" ? "" : `"${cut(words, QUOTED)}"`);

/** Whether it stands in the fills that a theme offers, which show only where a shape takes one of them; openpyxl leaves a theme's pictures out. */
function isOffered(t: XmlTokens, i: number): boolean {
  for (let k = i; k >= 0; k = t.parent[k] ?? -1) if (tagOf(t, k) === "fmtScheme") return true;
  return false;
}

/** The piece of a slide, a sheet or a page that holds the element; null for one in no piece, as a background. */
function pieceOf(t: XmlTokens, i: number): number | null {
  for (let k = i; k >= 0; k = t.parent[k] ?? -1) if (FRAMES.has(tagOf(t, k))) return k;
  return null;
}
function pieceName(t: XmlTokens, i: number): string {
  const piece = pieceOf(t, i);
  for (let k = piece ?? i; piece !== null && k < (t.pair[piece] ?? piece); k++) if (isElement(t, k) && tagOf(t, k) === "cNvPr") return attribute(t, k, "name") ?? "";
  return "";
}

/** What a reader would click: the cell, the words in the link, those of the run, or those of the piece. */
function linked(t: XmlTokens, i: number): string {
  const cell = attribute(t, i, "ref");
  if (cell !== undefined) return cell;
  const own = textContent(t, i);
  if (own.trim() !== "") return quoted(own);
  const look = t.parent[i] ?? -1;
  const holder = tagOf(t, look) === "rPr" ? (t.parent[look] ?? -1) : pieceOf(t, i);
  return quoted((holder === null || holder < 0 ? "" : textContent(t, holder)) || pieceName(t, i));
}

function lostAt(t: XmlTokens, i: number): Pick<Lost, "kind" | "name"> | null {
  const kind = BY_TAG.get(tagOf(t, i));
  if (kind === undefined || tagOf(t, t.parent[i] ?? i) === "buBlip" || (kind === "picture" && isOffered(t, i))) return null;
  if (kind === "link") return BY_ITSELF.test(attribute(t, i, "action") ?? "") ? null : { kind, name: linked(t, i) };
  return { kind, name: quoted(kind === "sheet" ? (attribute(t, i, "name") ?? "") : pieceName(t, i)) };
}

/** Whether a relationship of this type leads to a part that nothing in an element that begins so can show: a picture's number that is the notes page's there, as a slide's shapes copied into another deck leave it. */
function isOther(type: string, element: string): boolean {
  const kind = BY_TAG.get(/^(?:[\w.-]+:)?([\w.-]+)/u.exec(element)?.[1] ?? "");
  return kind !== undefined && kind !== "notes" && PART.test(type) && !LEADS[kind].test(type);
}

function lostIn({ doc, homes }: Homes): Lost[] {
  const at = new Map(homes);
  const out: Lost[] = [];
  for (const [part, home] of at) {
    const live = new Map<string, string>();
    for (const r of relationshipsOf(doc, part)) {
      const isThere = r.external || r.part === null || packagePart(doc, r.part) !== undefined;
      if (isThere) live.set(r.id, r.type.slice(r.type.lastIndexOf("/") + 1));
      else if (/\/(?:comments|notesSlide)$/u.test(r.type)) out.push({ kind: "notes", home, name: "" });
      if (r.part !== null && isThere && !at.has(r.part)) at.set(r.part, home);
    }
    const read = partXml(doc, part);
    if (read?.ok !== true) continue;
    const { text, tokens: t } = read.xml;
    for (const m of text.matchAll(NAMED)) {
      const id = m[1] ?? "";
      const type = live.get(id);
      if (type !== undefined && !isOther(type, text.slice(text.lastIndexOf("<", m.index) + 1, m.index))) continue;
      const i = tokenAt(t, m.index);
      if (i < 0 || !isElement(t, i)) continue;
      const given = attributesOf(t, i);
      // A link that gives a place as well says where to by itself.
      if (type !== undefined && given.some((a) => /^(?:anchor|location)$/u.test(localName(a.name)))) continue;
      const names = given.some((a) => a.raw === id && prefixOf(a.name) !== "" && REL.test(resolvePrefix(t, i, prefixOf(a.name)) ?? ""));
      const lost = names ? lostAt(t, i) : null;
      if (lost !== null) out.push({ ...lost, home });
    }
  }
  return out;
}

/** "the picture "Wall"", "the pictures "Wall" and "Gate"", "its picture". */
const called = (kind: string, names: readonly string[]): string => (names.length === 0 ? `its ${kind}` : `the ${kind}${names.length === 1 ? "" : "s"} ${some(names)}`);
const shown = (names: readonly string[], kind: string, does: string): readonly [string, string] =>
  names.length < 2
    ? [`${called(kind, names)} is not in the file, so it does not ${does}`, "Put it in the file, or take its frame out"]
    : [`${called(kind, names)} are not in the file, so they do not ${does}`, "Put them in the file, or take their frames out"];

/** What a reader sees of each kind, and what mends it. */
const SAID: Readonly<Record<Kind, (names: readonly string[]) => readonly [seen: string, fix: string]>> = {
  picture: (names) => shown(names, "picture", "show"),
  chart: (names) => shown(names, "chart", "show"),
  diagram: (names) => shown(names, "diagram", "show"),
  film: (names) => shown(names, "film", "play"),
  link: (names) => [`${names.length < 2 ? `the link on ${names[0] ?? "it"} leads` : `the links on ${some(names)} lead`} nowhere, as the file does not say where to`, names.length < 2 ? "Give it what it is to lead to, or take it off" : "Give them what they are to lead to, or take them off"],
  drawing: () => ["what is drawn on it, as charts and pictures, is not in the file, so none of it shows", "Put it in the file, or take the <drawing> that names it out"],
  table: () => ["a table of it is not in the file, so its cells show without the table's look and filter", "Put the table in the file, or take the <tablePart> that names it out"],
  figures: () => ["the workbook behind its chart is not in the file, so nobody can open the chart's figures to change them", "Put the workbook in the file, or take the <c:externalData> that names it out"],
  sheet: (names) => [`nothing of the sheet ${some(names)} is in the file, so it shows empty`, "Put its part in the file and lead to it, or take the sheet off the list"],
  notes: () => ["its notes are not in the file, so none shows", "Put them in the file, or take out the relationship that names them"],
};

const keyOf = (x: Lost): string => `leads nowhere ${x.kind} ${x.name}`;

/** One line a kind of thing, with its places; what the old file named and did not hold is its own. */
export function leadsNowhere(was: Homes | null, now: Homes): Finding[] {
  const lost = lostIn(now);
  const had = new Set(was === null || lost.length === 0 ? [] : lostIn(was).map(keyOf));
  return [...Map.groupBy(lost.filter((x) => !had.has(keyOf(x))), (x) => x.kind)].map(([kind, all]) => {
    const [seen, fix] = SAID[kind]([...new Set(all.map((x) => x.name).filter((name) => name !== ""))]);
    return { key: all.map(keyOf).join("; "), at: some([...new Set(all.map((x) => x.home))]), seen, fix, rank: 1 };
  });
}
