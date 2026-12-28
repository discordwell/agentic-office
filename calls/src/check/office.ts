// What any Office file holds beside what it shows, a Word file, a workbook and a deck alike: the people and firms that
// its properties name, places on somebody's disk, and parts, pictures and sheets that nothing in it shows.
import type { OpenDocument } from "@agentic-office/contracts";
import type { PartName } from "@agentic-office/types";
import {
  attributesOf,
  childElements,
  decodeAttribute,
  decodeText,
  DEFAULT_LIMITS,
  fileProperties,
  localName,
  mainDocumentPart,
  openPackage,
  packageParts,
  partBytes,
  partKey,
  partXml,
  relationshipsOf,
  textContent,
  usedParts,
  type FileProperty,
} from "@agentic-office/service/core";
import type { Held } from "./types.ts";

export type Path = Extract<Held, { kind: "path" }>;
type Property = Extract<Held, { kind: "property" }>;
/** The line that stands at a place of a part's markup, by its offset; null for none. */
export type LineAt = (part: PartName, offset: number) => string | null;

const xmlText = (doc: OpenDocument, part: PartName): string => {
  const read = partXml(doc, part);
  return read?.ok === true ? read.xml.text : "";
};

/** At most so much of a text is given. */
const LONGEST = 200;
export const short = (text: string): string => {
  const one = text.replace(/\s+/gu, " ").trim();
  return one.length <= LONGEST ? one : `${one.slice(0, LONGEST - 1)}…`;
};
export const counted = (n: number, one: string, many = `${one}s`): string => `${n} ${n === 1 ? one : many}`;

const NAMES: readonly (readonly [FileProperty, Extract<Held, { kind: "name" }>["as"], string])[] = [
  ["author", "author", "as its author"],
  ["lastModifiedBy", "last_saved_by", "as who saved it last"],
  ["manager", "manager", "as the manager"],
  ["company", "company", "as the company"],
];
/** Names that a program puts there for nobody. */
const NOBODY = /^(?:python-docx|openpyxl|microsoft office user|user|author|unknown|-)?$/iu;
const WORDS: readonly (readonly [FileProperty, string])[] = [["title", "title"], ["subject", "subject"], ["keywords", "keywords"], ["description", "comments"], ["category", "category"]];

export const nameHeld = (name: string, as: Extract<Held, { kind: "name" }>["as"], said: string): Held => ({ kind: "name", name, as, count: 1, lines: [], said: `The file names ${name} ${said}.` });
const propertyHeld = (name: string, value: string, of = "properties"): Property => ({ kind: "property", name, value, count: 1, lines: [], said: `Its ${of} say ${name}: "${short(value)}".` });

/** The custom properties by name: a matter's number, and what a mail program or a server left. */
export function customProperties(doc: OpenDocument): { readonly name: string; readonly value: string }[] {
  const part = relationshipsOf(doc, null).find((r) => r.type.endsWith("/custom-properties"))?.part ?? null;
  const read = part === null ? undefined : partXml(doc, part);
  if (read?.ok !== true) return [];
  const t = read.xml.tokens;
  return childElements(t, t.root).flatMap((el) => {
    const name = attributesOf(t, el).find((a) => localName(a.name) === "name");
    const value = textContent(t, el).trim();
    return name === undefined || value === "" ? [] : [{ name: decodeAttribute(name.raw), value }];
  });
}

export function propertiesHeld(doc: OpenDocument): Held[] {
  const own = fileProperties(doc);
  return [
    ...NAMES.flatMap(([key, as, said]) => (NOBODY.test(own[key]?.trim() ?? "") ? [] : [nameHeld(own[key]?.trim() ?? "", as, said)])),
    ...WORDS.flatMap(([key, name]) => ((own[key] ?? "").trim() === "" ? [] : [propertyHeld(name, own[key] ?? "")])),
    ...customProperties(doc).map(({ name, value }) => propertyHeld(name, value)),
  ];
}

/** A place on a disk or in a house's network, and no address on the web. */
export const LOCAL: RegExp = /^(?:file:|smb:|[a-z]:[\\/]|\\\\|\/(?:users|home|volumes|tmp|private)\/)/iu;
const SCHEME = /^[a-z][a-z\d+.-]*:/iu;
const KINDS: readonly (readonly [RegExp, Path["as"], string])[] = [
  [/\/attachedTemplate$/u, "template", "It was made from the template"],
  [/\/hyperlink$/u, "link", "A link leads to"],
  [/\/image$/u, "picture", "A picture is read from"],
  [/\/(?:mailMergeSource|mailMergeHeaderSource)$/u, "data", "Its mail merge reads"],
  [/\/(?:externalLinkPath|xlExternalLinkPath\/\w+)$/u, "workbook", "A formula reads the workbook"],
];

const readable = (target: string): string => {
  try {
    return decodeURI(target);
  } catch {
    return target;
  }
};

/** What the file names on somebody's disk: by a relationship, in an attribute, as a picture's name, or in its properties. */
export function pathsHeld(doc: OpenDocument, lineAt: LineAt): Path[] {
  const found: { path: string; as: Path["as"]; said: string; line: string | null }[] = [];
  for (const source of [null, ...packageParts(doc).map((p) => p.name)]) {
    const text = source === null ? "" : xmlText(doc, source);
    for (const r of relationshipsOf(doc, source)) {
      if (!r.external) continue;
      const [, as, said] = KINDS.find(([type]) => type.test(r.type)) ?? [null, "other" as const, "It reads"];
      const beside = as === "workbook" || (as === "link" && !SCHEME.test(r.target) && !/^(?:#|\/\/|www\.)/iu.test(r.target) && r.target !== "");
      if (!LOCAL.test(r.target) && as !== "template" && !beside) continue;
      const at = text.indexOf(`"${r.id}"`);
      found.push({ path: readable(r.target), as, said, line: at < 0 || source === null ? null : lineAt(source, at) });
    }
  }
  for (const { name, xml } of packageParts(doc)) {
    if (xml === null || name.endsWith(".rels")) continue;
    for (const m of xml.text.matchAll(/(?<![\w:])((?:\w+:)?[\w.-]+)="((?:[A-Za-z]:\\|\\\\\w|file:\/\/)[^"]*)"/gu)) {
      const path = decodeAttribute(m[2] ?? "");
      const folder = /absPath$|^url$/u.test(m[1] ?? "") && name.includes("workbook");
      found.push({ path, as: folder ? "folder" : "other", said: folder ? "It was last saved in" : "A name in it is", line: lineAt(name, m.index) });
    }
    for (const m of xml.text.matchAll(/<(?:\w+:)?(Template|HyperlinkBase)>([^<]+)</gu)) {
      const path = decodeText(m[2] ?? "");
      if (LOCAL.test(path)) found.push({ path, as: m[1] === "Template" ? "template" : "folder", said: m[1] === "Template" ? "It was made from the template" : "Its links begin at", line: null });
    }
  }
  return pathsOnce(found);
}

/** Each path once, with the lines it stands on. */
export function pathsOnce(found: readonly { readonly path: string; readonly as: Path["as"]; readonly said: string; readonly line: string | null }[]): Path[] {
  return [...Map.groupBy(found, (f) => `${f.as} ${f.path}`).values()].flatMap((all) => {
    const [first] = all;
    if (first === undefined) return [];
    return [{ kind: "path" as const, path: first.path, as: first.as, count: all.length, lines: [...new Set(all.flatMap((f) => f.line ?? []))], said: `${first.said} ${first.path}.` }];
  });
}

const left = (text: string, where: string, said: string, count = 1, lines: readonly string[] = []): Held => ({ kind: "left_in_file", text, in: where, count, lines, said });
const SHEETS = /<(?:\w+:)?sheet\b[^>]*?\bname="([^"]*)"/gu;

/** The names of the sheets in the workbook behind a chart that the chart does not draw from. */
function otherSheets(doc: OpenDocument, chart: PartName): string[] {
  const book = relationshipsOf(doc, chart).find((r) => r.type.endsWith("/package"))?.part ?? null;
  const read = book === null ? null : partBytes(doc, book);
  const opened = read?.ok === true ? openPackage(read.bytes, DEFAULT_LIMITS, ["spreadsheet"]) : null;
  const text = opened?.ok === true ? xmlText(opened.doc, mainDocumentPart(opened.doc)) : "";
  const names = [...text.matchAll(SHEETS)].map((m) => decodeAttribute(m[1] ?? ""));
  const formulas = [...xmlText(doc, chart).matchAll(/<(?:\w+:)?f>([^<]*)</gu)].map((m) => decodeText(m[1] ?? "").replaceAll("''", "'"));
  return names.length < 2 ? [] : names.filter((name) => !formulas.some((f) => f.includes(`${name}!`) || f.includes(`${name}'!`)));
}

export function leftHeld(doc: OpenDocument, lineAt: LineAt): Held[] {
  const used = usedParts(doc);
  const preview = relationshipsOf(doc, null).some((r) => r.type.endsWith("/metadata/thumbnail"));
  const parts = packageParts(doc).filter((p) => !p.name.endsWith(".rels") && !/^\/\[content_types\]/iu.test(p.name));
  const strays = parts.filter((p) => !used.has(partKey(p.name))).map((p) => {
    const words = p.xml !== null ? short(decodeText(xmlText(doc, p.name).replace(/<[^>]*>/gu, " "))) : "";
    return left(words, p.name.slice(1), `Nothing in the file shows its part ${p.name.slice(1)}${words === "" ? "" : `, which says "${words}"`}.`);
  });
  const cuts = parts.flatMap((p) => (p.xml === null ? [] : [...p.xml.text.matchAll(/<a:srcRect\b([^>]*)>/gu)].filter((m) => [...(m[1] ?? "").matchAll(/\b[ltrb]="(-?\d+)"/gu)].some((x) => Number(x[1]) >= 1000)).map((m) => lineAt(p.name, m.index))));
  const sheets = parts.flatMap((p) => (/\/charts?\/[^/]*\.xml$/iu.test(p.name) || p.contentType?.includes("chart+xml") === true ? otherSheets(doc, p.name) : []));
  return [
    ...(preview ? [left("", "the preview picture", "It holds a picture of its first page as that was when somebody saved it.")] : []),
    ...strays,
    ...(cuts.length === 0 ? [] : [left("", "a picture that was cut to size", `${counted(cuts.length, "picture holds", "pictures hold")} the parts that were cut off.`, cuts.length, [...new Set(cuts.flatMap((l) => l ?? []))])]),
    ...(sheets.length === 0 ? [] : [left(sheets.join(", "), "the workbook behind a chart", `The workbook behind a chart holds ${counted(sheets.length, "sheet")} that it does not draw: ${sheets.join(", ")}.`, sheets.length)]),
  ];
}
