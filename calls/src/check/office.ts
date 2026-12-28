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
import { photoSays } from "./photo.ts";
import { hintsIn, type HintAt } from "../hints.ts";
import { holdsMacros, isSigned } from "../kept.ts";
import type { Hint } from "../types.ts";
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
/** Titles that a program gives a new file, and custom properties that it keeps its own settings in. */
const UNTITLED = /^(?:power ?point[- ]?(?:presentation|präsentation)|présentation powerpoint|presentación de powerpoint|slide 1|(?:document|book|presentation) ?1)$/iu;
const OF_PROGRAM = /^(?:AppVersion|DocSecurity|HyperlinksChanged|LinksUpToDate|ScaleCrop|ShareDoc|ContentTypeId|KSO\w*|ICV|WorkbookGuid|_MarkAsFinal|_?Slides?UpdateLink|_NewReviewCycle)$/iu;
const WORDS: readonly (readonly [FileProperty, string])[] = [["title", "title"], ["subject", "subject"], ["keywords", "keywords"], ["description", "comments"], ["category", "category"]];

export const nameHeld = (name: string, as: Extract<Held, { kind: "name" }>["as"], said: string): Held => ({ kind: "name", name, as, count: 1, lines: [], said: `The file names ${name} ${said}.` });
export const propertyHeld = (name: string, value: string, of = "properties"): Property => ({ kind: "property", name, value, count: 1, lines: [], said: `Its ${of} say ${name}: "${short(value)}".` });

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
    ...WORDS.flatMap(([key, name]) => ((own[key] ?? "").trim() === "" || (key === "title" && UNTITLED.test(own[key]?.trim() ?? "")) ? [] : [propertyHeld(name, own[key] ?? "")])),
    ...customProperties(doc).filter((p) => !OF_PROGRAM.test(p.name) && p.value !== own.company?.trim()).map(({ name, value }) => propertyHeld(name, value)),
  ];
}

/** A place on a disk or in a house's network, and no address on the web. */
export const LOCAL: RegExp = /^(?:file:|smb:|[a-z]:[\\/]|\\\\|\/(?:users|home|volumes|tmp|private)\/|[\w ]+:users:)/iu;
/** An attribute that is such a place, as a picture's name that is the path it was put in from. */
export const PATH_VALUE: RegExp = /(?<![\w:])((?:\w+:)?[\w.-]+)="((?:[A-Za-z]:\\|\\\\\w|file:\/\/|\/(?:Users|home|Volumes)\/|[\w ]{3,40}:Users:)[^"]*)"/gu;
const SCHEME = /^[a-z][a-z\d+.-]*:/iu;
const KINDS: readonly (readonly [RegExp, Path["as"], string])[] = [
  [/\/attachedTemplate$/u, "template", "It was made from the template"],
  [/\/hyperlink$/u, "link", "A link leads to"],
  [/\/image$/u, "picture", "A picture is read from"],
  [/\/(?:mailMergeSource|mailMergeHeaderSource)$/u, "data", "Its mail merge reads"],
  [/\/(?:externalLinkPath|xlExternalLinkPath\/\w+)$/u, "workbook", "A formula reads the workbook"],
];

/** Whether anything of a part goes by a relationship it has; what its settings and the file itself have goes by being there. */
const isNamed = (text: string, id: string, source: PartName | null): boolean => source === null || !/^\/(?:word|ppt|xl)\/(?!settings)/u.test(source) || text.includes(`"${id}"`) || text.includes(`'${id}'`) || /\/externalLinks\//u.test(source);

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
      if (!r.external || !isNamed(text, r.id, source)) continue;
      const [, as, said] = KINDS.find(([type]) => type.test(r.type)) ?? [null, "other" as const, "It reads"];
      const beside = as === "workbook" || (as === "link" && !SCHEME.test(r.target) && !/^(?:#|\/\/|www\.)/iu.test(r.target) && r.target !== "");
      if (!LOCAL.test(r.target) && as !== "template" && !beside) continue;
      const at = text.indexOf(`"${r.id}"`);
      found.push({ path: readable(r.target), as, said, line: at < 0 || source === null ? null : lineAt(source, at) });
    }
  }
  for (const { name, xml } of packageParts(doc)) {
    if (xml === null || name.endsWith(".rels")) continue;
    for (const m of xml.text.matchAll(PATH_VALUE)) {
      const path = decodeAttribute(m[2] ?? "");
      const folder = /absPath$|^url$/u.test(m[1] ?? "") && name.includes("workbook");
      found.push({ path, as: folder ? "folder" : "other", said: folder ? "It was last saved in" : "A name in it is", line: lineAt(name, m.index) });
    }
    for (const m of name.endsWith("/app.xml") ? xml.text.matchAll(/<vt:lpwstr>([^<]+)</gu) : []) {
      const path = decodeText(m[1] ?? "");
      if (LOCAL.test(path)) found.push({ path, as: "link", said: "Its properties name a link to", line: null });
    }
    for (const m of xml.text.matchAll(/<(?:\w+:)?(Template|HyperlinkBase)>([^<]+)</gu)) {
      const path = decodeText(m[2] ?? "");
      if (LOCAL.test(path)) found.push({ path, as: m[1] === "Template" ? "template" : "folder", said: m[1] === "Template" ? "It was made from the template" : "Its links begin at", line: null });
    }
  }
  for (const { name } of packageParts(doc)) {
    const read = /\/printerSettings\d*\.bin$/iu.test(name) ? partBytes(doc, name) : undefined;
    // A printer's settings begin with its name, 32 characters of two bytes each (DEVMODEW).
    const printer = read?.ok === true ? new TextDecoder("utf-16le").decode(read.bytes.subarray(0, 64)).replace(/\0.*$/su, "") : "";
    if (LOCAL.test(printer)) found.push({ path: printer, as: "other", said: "It was last printed on", line: null });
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

const HINTS: Readonly<Record<Hint["what"], string>> = { link: "A link says under the mouse", alt: "An alternative text says", alt_title: "The title beside an alternative text says", cell: "A cell asks for or answers" };
/** What shows only when somebody points at it, clicks it or has it read out, each text once with the lines it is on. */
export function hintsHeld(doc: OpenDocument, lineOf: (h: HintAt) => string | null): Held[] {
  return [...Map.groupBy(hintsIn(doc), (h) => `${h.what} ${h.text}`).values()].flatMap((all) => {
    const [first] = all;
    return first === undefined ? [] : [{ kind: "hint" as const, what: first.what, text: first.text, count: all.length, lines: [...new Set(all.flatMap((h) => lineOf(h) ?? []))], said: `${HINTS[first.what]}: "${short(first.text)}".` }];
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

const FILES = /\/(?:package|oleObject)$/u;
/** Whole files inside the file but those behind its charts, its macros and its signature. */
export function insideHeld(doc: OpenDocument, lineAt: LineAt): Held[] {
  const used = usedParts(doc);
  const files = packageParts(doc).flatMap(({ name }) =>
    /\/charts?\//u.test(name) || !used.has(partKey(name)) ? [] : relationshipsOf(doc, name).flatMap((r) => (r.part !== null && FILES.test(r.type) ? [{ file: r.part, by: name, at: xmlText(doc, name).indexOf(`"${r.id}"`) }] : [])),
  );
  return [
    ...files.map(({ file, by, at }): Held => ({ kind: "embedded", file: file.slice(1), count: 1, lines: [at < 0 ? "" : (lineAt(by, at) ?? "")].filter((l) => l !== ""), said: `A whole file is inside it: ${file.slice(1)}.` })),
    ...(holdsMacros(doc) ? [{ kind: "macros" as const, count: 1, lines: [], said: "It holds macros." }] : []),
    ...(isSigned(doc) ? [{ kind: "signature" as const, count: 1, lines: [], said: "It is signed." }] : []),
  ];
}

/** Data parts that no control shows: what a server or an add-in keeps in the file, often with people's names. */
export function strayData(doc: OpenDocument): { readonly part: PartName; readonly id: string; readonly text: string; readonly ofServer: boolean; readonly isQueries: boolean }[] {
  const main = mainDocumentPart(doc);
  const all = packageParts(doc).filter((p) => p.xml !== null && !/^\/customXml\//u.test(p.name)).map((p) => p.xml?.text ?? "");
  return relationshipsOf(doc, main).flatMap((r) => {
    if (r.part === null || !r.type.endsWith("/customXml")) return [];
    const xml = xmlText(doc, r.part);
    const props = relationshipsOf(doc, r.part).map((x) => (x.part === null ? "" : xmlText(doc, x.part)));
    const item = /itemID="([^"]+)"/u.exec(props.join(""))?.[1];
    if (item !== undefined && all.some((text) => text.toUpperCase().includes(item.toUpperCase()))) return [];
    const read = partXml(doc, r.part);
    const text = read?.ok === true ? short(textContent(read.xml.tokens, read.xml.tokens.root)) : "";
    return text === "" || /officeDocument\/2006\/bibliography"/u.test(xml) ? [] : [{ part: r.part, id: r.id, text, ofServer: OF_SERVER.test(xml), isQueries: /<(?:\w+:)?DataMashup\b/u.test(xml) }];
  });
}
const OF_SERVER = /schemas\.microsoft\.com\/(?:sharepoint|office\/(?:2006\/metadata|infopath|2006\/documentManagement))/u;

export function leftHeld(doc: OpenDocument, lineAt: LineAt): Held[] {
  const used = usedParts(doc);
  const preview = relationshipsOf(doc, null).some((r) => r.type.endsWith("/metadata/thumbnail"));
  const parts = packageParts(doc).filter((p) => !p.name.endsWith(".rels") && !/^\/\[content_types\]/iu.test(p.name));
  const strays = parts.filter((p) => !used.has(partKey(p.name))).flatMap((p) => {
    const words = p.xml !== null ? short(decodeText(xmlText(doc, p.name).replace(/<[^>]*>/gu, " "))) : "";
    // A look that nothing has is nobody's secret.
    if (p.xml !== null && words === "") return [];
    return left(words, p.name.slice(1), `Nothing in the file shows its part ${p.name.slice(1)}${words === "" ? "" : `, which says "${words}"`}.`);
  });
  const cuts = parts.flatMap((p) => (p.xml === null ? [] : [...p.xml.text.matchAll(/<a:srcRect\b([^>]*)>/gu)].filter((m) => [...(m[1] ?? "").matchAll(/\b[ltrb]="(-?\d+)"/gu)].some((x) => Number(x[1]) >= 1000)).map((m) => lineAt(p.name, m.index))));
  const sheets = parts.flatMap((p) => (/\/charts?\/[^/]*\.xml$/iu.test(p.name) || p.contentType?.includes("chart+xml") === true ? otherSheets(doc, p.name) : []));
  const addresses = parts.flatMap((p) => (p.xml === null ? [] : relationshipsOf(doc, p.name).filter((r) => r.external && !isNamed(p.xml?.text ?? "", r.id, p.name)).map((r) => readable(r.target))));
  const data = strayData(doc);
  const photos = parts.flatMap(({ name }): Held[] => {
    const read = used.has(partKey(name)) && /\.jpe?g$/iu.test(name) ? partBytes(doc, name) : undefined;
    const says = read?.ok === true ? photoSays(read.bytes) : null;
    if (says === null) return [];
    const people = says.people.join(", ");
    return [left(people, name.slice(1), `Its photo ${name.slice(1)} says${people === "" ? "" : ` whose it is, ${people}`}${people !== "" && says.place ? ", and" : ""}${says.place ? " where it was taken" : ""}.`)];
  });
  return [
    ...[...new Set(addresses)].map((x) => left(x, "the address of a link that is gone", `It still holds the address of a link that is gone: ${x}.`)),
    ...data.map((d) => d.isQueries ? left("", d.part.slice(1), "It keeps the queries that fetch its data, with where they fetch it from.") : left(d.text, d.part.slice(1), `Its data part ${d.part.slice(1)}, which nothing in the text shows, says "${d.text}".`)),
    ...(preview ? [left("", "the preview picture", "It holds a picture of its first page as that was when somebody saved it.")] : []),
    ...strays,
    ...photos,
    ...(cuts.length === 0 ? [] : [left("", "a picture that was cut to size", `${counted(cuts.length, "picture holds", "pictures hold")} the parts that were cut off.`, cuts.length, [...new Set(cuts.flatMap((l) => l ?? []))])]),
    ...(sheets.length === 0 ? [] : [left(sheets.join(", "), "the workbook behind a chart", `The workbook behind a chart holds ${counted(sheets.length, "sheet")} that it does not draw: ${sheets.join(", ")}.`, sheets.length)]),
  ];
}
