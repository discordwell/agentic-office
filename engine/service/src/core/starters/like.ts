// A new Word file in another file's look (`ao new --like`): the other file's package with its body cut to one empty
// paragraph and the properties of the section that it begins with, which hold the page set-up and the header and footer
// it shows. Its styles, numbering, theme and fonts stay byte for byte, as do the headers and footers with no tracked
// change, but where its people set another font on most of its words than its usual style has (like-words.ts). None of
// its text stays: the notes but their separators go, and so do its properties, which tell of the old file: its title
// and other words on it, the people who wrote and saved it, its dates, counts and company, and the custom ones but
// those its headers and footers show. Settings of the old file's work, not its look, go too: tracked changes on, a mail
// merge's data source, its variables, its template's place and the marks of its editing sessions. The parts nothing of
// this names go last (like-parts.ts).
import { DEFAULT_LIMITS } from "../opc/limits.ts";
import {
  mainDocumentPart,
  openPackage,
  packageParts,
  partXml,
  relationshipsOf,
  replaceParts,
  savePackage,
  type PartEdit,
} from "../opc/index.ts";
import type { OpenDocument, OwnList } from "@agentic-office/contracts";
import type { PartName } from "@agentic-office/types";
import { listsUsed } from "../styles/used-lists.ts";
import { decideWhole } from "../revisions/write/whole.ts";
import { asDocument } from "../join/stays.ts";
import { onlyLook } from "./like-parts.ts";
import { inWords, wordsUsed } from "./like-words.ts";
import { tableUsed } from "./like-table.ts";
import {
  attr,
  child,
  namedPart,
  nameElements,
  readDocument,
  referencesOf,
  relTypeIs,
  placesOf,
  sectionProps,
  withProtection,
  type Named,
} from "../wml/index.ts";
import {
  attribute,
  childElements,
  elementRange,
  namespaceOf,
  prefixOf,
  spliceXml,
  tagName,
  textContent,
  tokenizeXml,
  tokenText,
  type XmlTokens,
} from "../xml/index.ts";

const sourceOf = (t: XmlTokens, el: number): string => {
  const { from, to } = elementRange(t, el);
  return t.source.slice(from, to);
};

/** Fewer words than this on a section before a longer one are a cover's. */
const COVER = 60;
/**
 * The section that the document begins with, whose paper and heads a new one has: a letter's schedule on wide paper is
 * no letter. A cover, of few words before a section of many more, is passed over for what it covers.
 */
function begins(n: Named, sects: readonly number[]): number {
  const texts = placesOf(n, "w:t");
  let from = 0;
  const words = sects.map((s) => {
    // A section's properties stand in its last paragraph, before that one's words.
    const holder = n.name[n.t.parent[s] ?? -1] === "w:pPr" ? (n.t.parent[n.t.parent[s] ?? -1] ?? s) : s;
    const to = n.t.pair[holder] ?? holder;
    const own = texts.filter((t) => t >= from && t < to).map((t) => textContent(n.t, t)).join(" ");
    from = to;
    return own.match(/\p{L}+/gu)?.length ?? 0;
  });
  const [first = 0] = words;
  const most = words.indexOf(Math.max(...words));
  return sects[first < COVER && first * 5 < (words[most] ?? 0) ? most : 0] ?? -1;
}

/** The tokens of the body between which that section stands. */
function letterIn(n: Named): { readonly from: number; readonly to: number } {
  const sects = sectionProps(n);
  const k = sects.indexOf(begins(n, sects));
  return { from: k > 0 ? (sects[k - 1] ?? 0) : 0, to: sects[k] ?? n.t.count };
}

/**
 * The properties of that section as the new file's only ones, "" when the document has none: each header and footer it
 * shows is named in it, also one it takes from a section before (Same as Previous), and a tracked change of its set-up
 * is gone, which names who made it and when, as are the marks of the sessions that wrote it.
 */
function onlySection(n: Named, bare: boolean): string {
  const sects = sectionProps(n);
  const sect = begins(n, sects);
  if (sect < 0) return "";
  const shown = new Map<string, string>();
  for (const el of bare ? [] : sects.flatMap((s) => (s > sect ? [] : referencesOf(n, s))))
    shown.set(`${n.name[el] ?? ""} ${attr(n, el, "w", "type") ?? "default"}`, sourceOf(n.t, el));
  const own = childElements(n.t, sect).filter(
    (el) => n.name[el] !== "w:sectPrChange" && !referencesOf(n, sect).includes(el),
  );
  const tag = tokenText(n.t, sect)
    .replace(/\s[\w.-]+:rsid\w*="[^"]*"/gu, "")
    .replace(/\s*\/?>$/u, ">");
  const held = [...shown.values(), ...own.map((el) => sourceOf(n.t, el))].join("");
  return `${tag}${held}</${tagName(n.t, sect)}>`;
}

/** The main part with one empty paragraph and the properties of the section that it begins with in its body, those of no header with `bare`. */
function emptiedBody(n: Named, bare: boolean): string | null {
  const body = child(n, n.t.root, "w:body");
  if (body < 0) return null;
  const name = tagName(n.t, body);
  const { from, to } = elementRange(n.t, body);
  const open = tokenText(n.t, body).replace(/\s*\/?>$/u, ">");
  const text = `${open}<${prefixOf(name) === "" ? "" : `${prefixOf(name)}:`}p/>${onlySection(n, bare)}</${name}>`;
  return spliceXml(n.t.source, [{ from, to, text }]);
}

/** Footnotes or endnotes with only their separators, the notes that have a w:type. */
function separatorsOnly(text: string, kind: "footnote" | "endnote"): string {
  const note = new RegExp(
    `<((?:[\\w.-]+:)?)${kind}\\b([^>]*?)(?:/>|>[\\s\\S]*?</\\1${kind}>)`,
    "gu",
  );
  return text.replace(note, (whole: string, _p: string, attrs: string) =>
    /\btype="/u.test(attrs) ? whole : "",
  );
}

/** The settings that are of the old file's work: each element with all it holds. */
const SETTINGS_GONE =
  /<((?:[\w.-]+:)?(?:trackRevisions|mailMerge|attachedTemplate|docVars|rsids|docId))(?:\s[^>]*)?(?:\/>|(?<!\/)>[\s\S]*?<\/\1>)/gu;

/** The root's namespace of each kind of property part, by its end: a Strict file's extended and custom ones differ. */
const PROPERTIES = /\/(?:core-properties|extended-?properties|custom-?properties)$/iu;

/** The custom properties the fields of the file's headers and footers show, in lower case as Word matches them. */
function shownProperties(doc: OpenDocument, main: PartName): ReadonlySet<string> {
  const instructions = relationshipsOf(doc, main).flatMap((r) => {
    const n =
      relTypeIs(r.type, "header") || relTypeIs(r.type, "footer") ? namedPart(doc, r.part) : null;
    if (n === null) return [];
    const els = Array.from({ length: n.t.count }, (_, i) => i);
    const complex = els.filter((i) => n.name[i] === "w:instrText").map((i) => textContent(n.t, i));
    return [complex.join(""), ...els.map((i) => attr(n, i, "w", "instr") ?? "")];
  });
  const named = /\bDOCPROPERTY\s+(?:"([^"]+)"|([^\s"]+))/giu;
  return new Set(
    instructions.flatMap((s) =>
      [...s.matchAll(named)].map((m) => (m[1] ?? m[2] ?? "").toLowerCase()),
    ),
  );
}

/**
 * A property part with none of the old file's properties, but the custom ones in `shown`: Word prints an error in the
 * place of a field whose property is gone, and the headers and footers stay.
 */
function propertiesGone(t: XmlTokens, shown: ReadonlySet<string>): string {
  const gone = childElements(t, t.root).filter(
    (el) => !shown.has((attribute(t, el, "name") ?? "").toLowerCase()),
  );
  return spliceXml(
    t.source,
    gone.map((el) => ({ ...elementRange(t, el), text: "" })),
  );
}

/** What becomes of one part's text, a property part's by its root and any other's by its name; null: it stays. */
function editOf(
  name: string,
  t: XmlTokens,
  main: string,
  shown: ReadonlySet<string>,
  bare: boolean,
): string | null {
  const local = name.toLowerCase();
  const text = t.source;
  if (local === main.toLowerCase()) return emptiedBody(nameElements(t), bare);
  if (local.endsWith("/footnotes.xml")) return separatorsOnly(text, "footnote");
  if (local.endsWith("/endnotes.xml")) return separatorsOnly(text, "endnote");
  if (local.endsWith("/settings.xml")) {
    const kept = text.replace(SETTINGS_GONE, "");
    // What a person may do in the old file's words is no look of other files' words.
    const read = bare ? tokenizeXml(kept) : null;
    return read?.ok === true ? withProtection(nameElements(read.tokens), null) : kept;
  }
  return PROPERTIES.test(namespaceOf(t, t.root)) ? propertiesGone(t, shown) : null;
}

/** What a file made like another starts from: its bytes, the lists that file's body used and the look of its tables. */
export interface MadeLike {
  readonly bytes: Uint8Array;
  readonly lists: readonly OwnList[];
  readonly table: string | null;
}

/** What a file made like this one starts from, or why it cannot give it. `bare`: for words with headers and footers of their own, so with none of its own, nor its protection. */
export function docxLike(bytes: Uint8Array, bare = false): MadeLike | string {
  const opened = openPackage(bytes, DEFAULT_LIMITS);
  if (!opened.ok) return opened.refusal.detail;
  const doc = opened.doc;
  const main = mainDocumentPart(doc);
  const shown = bare ? new Set<string>() : shownProperties(doc, main);
  const edits: PartEdit[] = [];
  for (const part of packageParts(doc)) {
    const read = part.xml === null ? undefined : partXml(doc, part.name);
    if (read === undefined || !read.ok) continue;
    const next = editOf(part.name, read.xml.tokens, main, shown, bare);
    if (next === null && part.name === main) return "its body could not be read";
    if (next !== null && next !== read.xml.text) edits.push({ part: part.name, text: next });
  }
  const cut = replaceParts(doc, edits);
  // Its headers and footers with their tracked changes accepted, so that none names who made it and when.
  const look = cut.ok ? onlyLook(decideWhole(cut.doc, "accept")) : cut;
  // Made in the look of a template or of a file with macros, it is a document all the same.
  const made = look.ok ? asDocument(look.doc) : look;
  if (!made.ok) return made.refusal.detail;
  const wdoc = readDocument(doc);
  const body = namedPart(doc, main);
  const words = bare || body === null ? null : wordsUsed(wdoc, letterIn(body));
  return { bytes: savePackage(words === null ? made.doc : inWords(made.doc, words)), lists: listsUsed(wdoc), table: tableUsed(wdoc) };
}
