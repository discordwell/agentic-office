// A new Word file in another file's look (`ao new --like`): the other file's package with its body cut to one empty
// paragraph and its last section's properties, which hold the page set-up and the header and footer it shows. Its
// styles, numbering, theme, fonts, headers and footers stay byte for byte. None of its text stays: the comments go,
// the notes but their separators go, and so do the title and subject of its properties. Its history goes with them:
// its author's name, the name of who last saved it, its dates and its count of saves. Settings that belong to the
// old file's work, not its look, go too: tracked changes on, and a mail merge's data source.
import { DEFAULT_LIMITS } from "../opc/limits.ts";
import {
  mainDocumentPart,
  openPackage,
  packageParts,
  partXml,
  replaceParts,
  savePackage,
  type PartEdit,
} from "../opc/index.ts";
import type { OwnList } from "@agentic-office/contracts";
import { listsUsed } from "../styles/used-lists.ts";
import { readDocument } from "../wml/index.ts";

/** The last element of `body` when it is a section's properties, `<w:sectPr …>…</w:sectPr>` or `<w:sectPr …/>`. */
function lastSection(body: string, prefix: string): string {
  const at = body.lastIndexOf(`<${prefix}sectPr`);
  if (at < 0) return "";
  const tail = body.slice(at).trimEnd();
  return tail.endsWith(`</${prefix}sectPr>`) || /^<[^>]*\/>$/u.test(tail) ? tail : "";
}

/** The main part with one empty paragraph and its last section's properties in its body. */
function emptiedBody(text: string): string | null {
  const m = /<((?:[\w.-]+:)?)body(\s[^>]*)?>([\s\S]*)<\/\1body>/u.exec(text);
  if (m === null) return null;
  const prefix = m[1] ?? "";
  const open = `<${prefix}body${m[2] ?? ""}>`;
  const body = `${open}<${prefix}p/>${lastSection(m[3] ?? "", prefix)}</${prefix}body>`;
  return `${text.slice(0, m.index)}${body}${text.slice(m.index + m[0].length)}`;
}

/** A part with its root element kept and all it held gone. */
function emptiedRoot(text: string): string {
  const m = /<([\w.-]+:)?([\w.-]+)(\s[^>]*)?>/u.exec(
    text.replace(/<\?[\s\S]*?\?>|<!--[\s\S]*?-->/gu, (x) => " ".repeat(x.length)),
  );
  if (m === null || m[0].endsWith("/>")) return text;
  const end = m.index + m[0].length;
  return `${text.slice(0, end)}</${m[1] ?? ""}${m[2] ?? ""}>`;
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

const SETTINGS_GONE = [
  /<(?:[\w.-]+:)?trackRevisions\b[^>]*\/>/gu,
  /<((?:[\w.-]+:)?)mailMerge\b[\s\S]*?<\/\1mailMerge>/gu,
];
const PROPERTIES_EMPTIED = [
  "dc:title",
  "dc:subject",
  "dc:description",
  "cp:keywords",
  "dc:creator",
  "cp:lastModifiedBy",
];
/** The old file's history, which a new file has none of: each element goes whole, as a new file's starter has none. */
const PROPERTIES_GONE = ["dcterms:created", "dcterms:modified", "cp:lastPrinted", "cp:revision"];
/** `text` with each of these elements replaced by what `to` makes of its name. */
const elements = (text: string, names: readonly string[], to: (el: string) => string): string =>
  names.reduce(
    (t, el) => t.replace(new RegExp(`<${el}(?:\\s[^>]*)?>[\\s\\S]*?</${el}>`, "gu"), to(el)),
    text,
  );

/** What becomes of one part's text, by its name; null: it stays. */
function editOf(name: string, text: string, main: string): string | null {
  const local = name.toLowerCase();
  if (local === main.toLowerCase()) return emptiedBody(text);
  if (/\/comments(extended|ids|extensible)?\.xml$/u.test(local)) return emptiedRoot(text);
  if (local.endsWith("/footnotes.xml")) return separatorsOnly(text, "footnote");
  if (local.endsWith("/endnotes.xml")) return separatorsOnly(text, "endnote");
  if (local.endsWith("/settings.xml"))
    return SETTINGS_GONE.reduce((t, re) => t.replace(re, ""), text);
  if (local === "/docprops/core.xml")
    return elements(
      elements(text, PROPERTIES_EMPTIED, (el) => `<${el}></${el}>`),
      PROPERTIES_GONE,
      () => "",
    );
  return null;
}

/** The new file's bytes and the lists the other file's body used, or why the other file cannot give them. */
export function docxLike(
  bytes: Uint8Array,
): { readonly bytes: Uint8Array; readonly lists: readonly OwnList[] } | string {
  const opened = openPackage(bytes, DEFAULT_LIMITS);
  if (!opened.ok) return opened.refusal.detail;
  const doc = opened.doc;
  const main = mainDocumentPart(doc);
  const edits: PartEdit[] = [];
  for (const part of packageParts(doc)) {
    const read = part.xml === null ? undefined : partXml(doc, part.name);
    if (read === undefined || !read.ok) continue;
    const next = editOf(part.name, read.xml.text, main);
    if (next === null && part.name === main) return "its body could not be read";
    if (next !== null && next !== read.xml.text) edits.push({ part: part.name, text: next });
  }
  const made = replaceParts(doc, edits);
  return made.ok
    ? { bytes: savePackage(made.doc), lists: listsUsed(readDocument(doc)) }
    : made.refusal.detail;
}
