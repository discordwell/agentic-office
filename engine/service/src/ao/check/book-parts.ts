// What a workbook keeps in parts of its own, or past its cells, and that a program which does not know it leaves out as
// it saves the file: the pictures in a page's header, behind the cells and in a cell, check boxes in cells, the ranges a
// protected sheet leaves open, and the connections its tables are filled by.
import type { OpenDocument } from "@agentic-office/contracts";
import type { PartName } from "@agentic-office/types";
import { packagePart, packageParts, partBytes } from "../../core/index.ts";
import type { SheetModel } from "../../core/sml/index.ts";
import { decodeAttribute } from "../../core/xml/index.ts";
import { mediaSign, partAt } from "./media.ts";

const attr = (tag: string, name: string): string => decodeAttribute(new RegExp(`\\s${name}="([^"]*)"`, "u").exec(tag)?.[1] ?? "");
/** A part's text as it stands: VML may be no well-formed XML. */
export function textOf(doc: OpenDocument, part: string | null): string {
  const xml = part === null ? undefined : packagePart(doc, part as PartName)?.xml?.text;
  if (xml !== undefined || part === null) return xml ?? "";
  const read = partBytes(doc, part);
  return read?.ok === true ? new TextDecoder().decode(read.bytes) : "";
}
/** What stands in a sheet's part past its cells. */
function tailOf(doc: OpenDocument, s: SheetModel): string {
  const xml = textOf(doc, s.part);
  return xml.slice(Math.max(0, xml.lastIndexOf("sheetData")));
}
/** Its own bytes, and where it stands. */
interface Picture {
  readonly same: string;
  readonly place: string;
}

const SHAPE = /<v:shape\b([^>]*)>([\s\S]*?)<\/v:shape>/gu;
/** The pictures that the sheet's headers and footers print, by the letter of theirs: LH is the left of a header. */
function pagePictures(doc: OpenDocument, s: SheetModel, tail: string): Picture[] {
  const rel = /<(?:\w+:)?legacyDrawingHF\b[^>]*?\s\w+:id="([^"]+)"/u.exec(tail)?.[1];
  const part = rel === undefined || s.part === null ? null : partAt(doc, s.part, rel);
  if (part === null) return [];
  return [...textOf(doc, part).matchAll(SHAPE)].flatMap(([, open = "", inside = ""]) => {
    const side = /^[LCR]([HF])/u.exec(attr(open, "id"))?.[1];
    const image = attr(/<v:imagedata\b[^>]*>/u.exec(inside)?.[0] ?? "", "o:relid");
    return side === undefined || image === "" ? [] : [{ same: mediaSign(doc, partAt(doc, part, image)), place: side === "H" ? "in its page header" : "in its page footer" }];
  });
}
function behindCells(doc: OpenDocument, s: SheetModel, tail: string): Picture[] {
  const rel = /<(?:\w+:)?picture\b[^>]*?\s\w+:id="([^"]+)"/u.exec(tail)?.[1];
  return rel === undefined || s.part === null ? [] : [{ same: mediaSign(doc, partAt(doc, s.part, rel)), place: "behind its cells" }];
}

/** A range of a protected sheet that may be typed in all the same, by the name it was given. */
export interface Open {
  readonly name: string;
  readonly at: string;
}
/** What a sheet has past its cells: the pictures on its printed pages and behind it, and the ranges left open under its protection. */
export function pastCells(doc: OpenDocument, s: SheetModel): { readonly pictures: readonly Picture[]; readonly open: readonly Open[] } {
  const tail = tailOf(doc, s);
  return {
    pictures: [...pagePictures(doc, s, tail), ...behindCells(doc, s, tail)],
    open: [...tail.matchAll(/<(?:\w+:)?protectedRange\b[^>]*>/gu)].map(([tag]) => ({ name: attr(tag, "name"), at: attr(tag, "sqref").trim().split(/\s+/u).join(", ") })),
  };
}

/** The connections that fill tables of the workbook from a database, a file or a query, by name; not those marked as deleted. */
export const connections = (doc: OpenDocument): readonly string[] =>
  [...textOf(doc, "/xl/connections.xml").matchAll(/<(?:\w+:)?connection\b[^>]*>/gu)].flatMap(([tag]) => (/^(?:1|true)$/u.test(attr(tag, "deleted")) ? [] : [attr(tag, "name")]));

/** A value that a cell shows and that its own part of the file holds: the kind of its structure, and a picture's own bytes. */
export interface RichValue {
  readonly kind: string;
  readonly picture?: string;
}
/** What each number of a cell's `vm` stands for ([MS-XLSX] 2.3.6 to 2.3.8): by its place among the values' metadata, the rich
 *  value there, that value's structure and, for a picture placed in the cell, the relationship it names. */
export function richValues(doc: OpenDocument): ReadonlyMap<number, RichValue> {
  const named = (end: string): PartName | null => packageParts(doc).find((p) => p.name.toLowerCase().endsWith(end))?.name ?? null;
  const [structures, values, rels] = ["/rdrichvaluestructure.xml", "/rdrichvalue.xml", "/richvaluerel.xml"].map((end) => named(end));
  if (structures == null || values == null) return new Map();
  const kinds = [...textOf(doc, structures).matchAll(/<s\b[^>]*\st="([^"]*)"/gu)].map((m) => m[1] ?? "");
  const images = rels == null ? [] : [...textOf(doc, rels).matchAll(/<rel\b[^>]*?\s\w+:id="([^"]+)"/gu)].map((m) => mediaSign(doc, partAt(doc, rels, m[1] ?? null)));
  const rich = [...textOf(doc, values).matchAll(/<rv\b[^>]*\ss="(\d+)"[^>]*?(?:\/>|>([\s\S]*?)<\/rv>)/gu)].map(([, s, inside = ""]): RichValue => {
    const kind = kinds[Number(s)] ?? "";
    const picture = kind === "_localImage" ? images[Number(/<v>(\d+)<\/v>/u.exec(inside)?.[1] ?? -1)] : undefined;
    return { kind, ...(picture === undefined ? {} : { picture }) };
  });
  const meta = textOf(doc, "/xl/metadata.xml");
  const future = [...(/<futureMetadata\b[^>]*name="XLRICHVALUE"[\s\S]*?<\/futureMetadata>/u.exec(meta)?.[0] ?? "").matchAll(/<\w+:rvb\b[^>]*\si="(\d+)"/gu)].map((m) => rich[Number(m[1])]);
  const of = [...(/<valueMetadata\b[\s\S]*?<\/valueMetadata>/u.exec(meta)?.[0] ?? "").matchAll(/<rc\b[^>]*\sv="(\d+)"/gu)].map((m) => future[Number(m[1])]);
  return new Map(of.flatMap((v, k) => (v === undefined ? [] : [[k + 1, v] as const])));
}

/** The formats of cells that show TRUE and FALSE as check boxes ([MS-XLSX] 2.3.17). */
export function boxFormats(doc: OpenDocument): ReadonlySet<number> {
  if (!packageParts(doc).some((p) => p.name.toLowerCase().endsWith("/featurepropertybag.xml"))) return new Set();
  const list = /<cellXfs\b[\s\S]*?<\/cellXfs>/u.exec(textOf(doc, "/xl/styles.xml"))?.[0] ?? "";
  return new Set([...list.matchAll(/<xf\b[^>]*?(?:\/>|>[\s\S]*?<\/xf>)/gu)].flatMap(([xf], k) => (/<\w+:xfComplement\b/u.test(xf) ? [k] : [])));
}
