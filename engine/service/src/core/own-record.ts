// What an Office file keeps of its own pages beside them: a small picture of the first one, and among its properties the
// list of its titles. Office makes both anew as it saves. Here a file that is changed loses the picture, which shows the
// page as it was, and its list has the slides, sheets or headings that it has now, so that a name somebody took out of a
// title stands in neither. Under which words a list stands is in the language of the program that wrote it, so a group of
// titles is known by its place and by what it holds.
import type { OpenDocument } from "@agentic-office/contracts";
import type { PartName } from "@agentic-office/types";
import { appPropsPart, titleOfSlide, UNTITLED } from "./deck-refs/app-props.ts";
import { prefixed } from "./deck-refs/xml-edits.ts";
import { PartPlan } from "./deck-write/parts.ts";
import { DEFAULT_LIMITS, fileProperties, openPackage, type PackageKind, partXml, relationshipsOf, savePackage } from "./opc/index.ts";
import { readDeck, type DeckModel } from "./pml/index.ts";
import { EXT_PROPS, kid, kids } from "./pml/xml.ts";
import { viewOf } from "./projection/index.ts";
import { readWorkbook, type WorkbookModel } from "./sml/index.ts";
import { childElements, elementRange, tagName, textContent } from "./xml/access.ts";
import { escapeText } from "./xml/escape.ts";
import type { XmlTokens } from "./xml/tokenize.ts";

const VT = "http://schemas.openxmlformats.org/officeDocument/2006/docPropsVTypes";
const PREVIEW = /\/metadata\/thumbnail$/u;

/** Titles under one word of the list, "Slide Titles", "Worksheets". */
interface Group {
  readonly label: string;
  readonly titles: readonly string[];
}

/** The list's two vectors, the words with a count each and the titles one after the other; null where it has none. */
function vectorsOf(t: XmlTokens): readonly [pairs: number, titles: number] | null {
  const [pairs, titles] = ["HeadingPairs", "TitlesOfParts"].map((name) => kid(t, kid(t, t.root, name, EXT_PROPS) ?? t.root, "vector", VT));
  return pairs === undefined || titles === undefined ? null : [pairs, titles];
}
/** The groups of the list; none where the counts and the titles do not go together. */
function groupsIn(t: XmlTokens, [pairs, titles]: readonly [number, number]): Group[] {
  const said = kids(t, pairs, "variant", VT).map((v) => textContent(t, v));
  const all = childElements(t, titles).map((el) => textContent(t, el));
  const out: Group[] = [];
  for (let k = 0; k + 1 < said.length; k += 2) out.push({ label: said[k] ?? "", titles: all.splice(0, Number(said[k + 1])) });
  return all.length === 0 && out.every((g, k) => g.titles.length === Number(said[2 * k + 1])) ? out : [];
}

/** The document without the picture of its first page, and with the list of its titles as `now` makes it of the groups it has. */
function recorded(doc: OpenDocument, now: (groups: readonly Group[]) => readonly Group[]): OpenDocument {
  const plan = new PartPlan(doc);
  const pictures = relationshipsOf(doc, null).filter((r) => PREVIEW.test(r.type));
  for (const r of pictures) plan.unrelate(null, r.id);
  const listed = listNow(doc, plan, now);
  if (pictures.length === 0 && !listed) return doc;
  const built = plan.build();
  return built.ok ? built.doc : doc;
}
/** Writes the list where it is another one; whether it is. */
function listNow(doc: OpenDocument, plan: PartPlan, now: (groups: readonly Group[]) => readonly Group[]): boolean {
  const part: PartName | null = appPropsPart(doc);
  const read = part === null ? undefined : partXml(doc, part);
  const t = read?.ok === true ? read.xml.tokens : null;
  const vectors = t === null ? null : vectorsOf(t);
  if (part === null || t === null || vectors === null) return false;
  const was = groupsIn(t, vectors);
  const next = now(was).filter((g) => g.titles.length > 0);
  if (JSON.stringify(was) === JSON.stringify(next)) return false;
  const [pairs, titles] = vectors;
  const put = (vector: number, base: string, items: readonly string[]): void => {
    const name = tagName(t, vector);
    // A file need not have the list: with nothing to say it goes, as one does whose counts say nothing.
    const holder = elementRange(t, t.parent[vector] ?? vector);
    plan.splice(part, items.length === 0 ? { ...holder, text: "" } : { ...elementRange(t, vector), text: `<${name} size="${items.length}" baseType="${base}">${items.join("")}</${name}>` });
  };
  const [variant, lpstr, i4] = ["variant", "lpstr", "i4"].map((x) => prefixed(t, pairs, x));
  const text = (words: string): string => `<${lpstr}>${escapeText(words)}</${lpstr}>`;
  put(pairs, "variant", next.flatMap((g) => [`<${variant}>${text(g.label)}</${variant}>`, `<${variant}><${i4}>${g.titles.length}</${i4}></${variant}>`]));
  put(titles, "lpstr", next.flatMap((g) => g.titles.map(text)));
  return true;
}

/** PowerPoint's fonts, themes and at last the titles of its slides; a slide without one is listed in the program's own words. */
export const deckRecorded = (doc: OpenDocument, deck: DeckModel): OpenDocument =>
  recorded(doc, (groups) => {
    const last = groups.at(-1);
    const titles = deck.slides.map((s, k) => {
      const [own, had] = [titleOfSlide(s), last?.titles[k] ?? ""];
      return own === UNTITLED && /powerpoint/iu.test(had) ? had : own;
    });
    return last === undefined ? [] : [...groups.slice(0, -1), { label: last.label, titles }];
  });

/** Excel's sheets, and after them the sheets that are a chart and the names, of which those that are gone go. */
export const bookRecorded = (doc: OpenDocument, { sheets, names }: WorkbookModel): OpenDocument =>
  recorded(doc, (groups) => {
    const [cells, charts] = [sheets.filter((s) => s.kind !== "chartsheet").map((s) => s.name), sheets.filter((s) => s.kind === "chartsheet").map((s) => s.name)];
    const known = new Set(names.map((n) => n.name.replace(/^_xlnm\./u, "").toLowerCase()));
    const isName = (title: string): boolean => known.has((title.split("!").at(-1) ?? "").toLowerCase());
    return groups.map((g, k) => {
      if (k === 0) return { ...g, titles: cells.length > 0 ? cells : charts };
      return { ...g, titles: g.titles.some(isName) ? g.titles.filter(isName) : k === 1 && cells.length > 0 ? charts : [] };
    });
  });

const headingsOf = (doc: OpenDocument): string[] =>
  (viewOf(doc).stories.find((s) => s.scope === "body")?.blocks ?? []).flatMap(({ kind, body }) => (kind === "heading" && body.k === "text" && body.text.trim() !== "" ? [`${"    ".repeat((body.headingLevel ?? 1) - 1)}${body.text.replace(/\s+/gu, " ").trim()}`] : []));

/** Word's own title of the file, under one word or under two of two languages, and its headings where they are listed, four spaces in for each level. */
export const wordRecorded = (doc: OpenDocument): OpenDocument =>
  recorded(doc, (groups) => {
    const title = fileProperties(doc).title ?? "";
    const headings = groups.length < 2 ? [] : headingsOf(doc);
    return groups.map((g, k) => {
      if (k === 0 || (g.titles.length === 1 && g.titles[0] === groups[0]?.titles[0])) return { ...g, titles: [title] };
      const flat = (all: readonly string[]): string => all.map((x) => x.replace(/\s+/gu, " ").trim()).join("\n");
      return flat(headings) === flat(g.titles) ? g : { ...g, titles: headings };
    });
  });

/** The same of a file's bytes, which are given back where nothing of it is to change. */
export function recordedFile(file: Uint8Array): Uint8Array {
  const open = (kind: PackageKind): OpenDocument | null => {
    const r = openPackage(file, DEFAULT_LIMITS, [kind]);
    return r.ok ? r.doc : null;
  };
  const word = open("wordprocessing");
  const book = word === null ? open("spreadsheet") : null;
  const deck = word === null && book === null ? open("presentation") : null;
  const doc = word ?? book ?? deck;
  if (doc === null) return file;
  // Most files that are made have neither, and nothing else of them is read then.
  if (recorded(doc, (groups) => groups.map((g) => ({ ...g, label: "" }))) === doc) return file;
  let now = word === null ? doc : wordRecorded(doc);
  if (book !== null) {
    const read = readWorkbook(book);
    if (read.ok) now = bookRecorded(book, read.model);
  } else if (deck !== null) {
    const read = readDeck(deck);
    if (read.ok) now = deckRecorded(deck, read.model);
  }
  return now === doc ? file : savePackage(now);
}
