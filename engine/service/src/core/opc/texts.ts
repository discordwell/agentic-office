// The texts of some of a package's parts, read from its archive alone: the package is not opened for them, and nothing
// else of it is unpacked.
import type { OpenLimits } from "@agentic-office/contracts";
import type { Steps } from "@agentic-office/contracts/turns";
import type { PartName } from "@agentic-office/types";
import { workMeter } from "../xml/meter.ts";
import { CONTENT_TYPES_PART, contentTypeOf, parseContentTypes } from "./content-types.ts";
import { entryBytes } from "./inflate.ts";
import { kindOfMain, type PackageKind } from "./kind.ts";
import { partKey, partNameOf, relationshipsPartOf } from "./part-name.ts";
import { parseRelationships } from "./relationships.ts";
import { decodePart, readPart, type LazyXml } from "./xml-part.ts";
import { readZip } from "./zip-read.ts";

export interface Texts {
  readonly kind: PackageKind;
  readonly parts: readonly { readonly type: string; readonly xml: LazyXml }[];
}

/**
 * The parts whose content type, in lower case, `wanted` takes. The slides of a deck and the sheets of a workbook stand in
 * the order they are shown in, any others behind them as the archive has them. Null for what is no Word file, workbook or
 * deck, and where one of the parts does not read.
 */
export function* textSteps(bytes: Uint8Array, limits: OpenLimits, wanted: RegExp): Steps<Texts | null> {
  const meter = workMeter();
  const zip = readZip(bytes, limits, meter);
  if (!zip.ok) return null;
  const entries = new Map(zip.archive.entries.flatMap((e) => (e.folder ? [] : [[partKey(partNameOf(e.name)), e] as const])));
  const read = (part: PartName, as: typeof decodePart): LazyXml | null => {
    const entry = entries.get(partKey(part));
    const data = entry === undefined ? null : entryBytes(entry, limits, meter);
    const xml = data?.ok === true ? as(part, data.bytes, meter) : null;
    return xml?.ok === true ? xml.xml : null;
  };
  const list = read(CONTENT_TYPES_PART, readPart);
  const types = list === null ? null : parseContentTypes(list.tokens);
  if (types?.ok !== true) return null;
  const typed = [...entries.values()].map((e) => ({ name: partNameOf(e.name), type: (contentTypeOf(types.types, partNameOf(e.name)) ?? "").toLowerCase() }));
  const main = typed.find((p) => kindOfMain(p.type) !== null);
  const kind = main === undefined ? null : kindOfMain(main.type);
  if (main === undefined || kind === null) return null;

  const shown = new Map<string, number>();
  if (kind !== "wordprocessing") {
    const [text, rels] = [read(main.name, decodePart)?.text, read(relationshipsPartOf(main.name), readPart)];
    const links = rels === null ? null : parseRelationships(rels.tokens, main.name);
    const byId = new Map(links?.ok === true ? links.relationships.map((r) => [r.id, r.part] as const) : []);
    for (const [, id = ""] of (text ?? "").matchAll(/\s\w+:id="([^"]*)"/gu)) shown.set(partKey(byId.get(id) ?? ""), shown.size);
  }
  const place = (name: PartName): number => shown.get(partKey(name)) ?? Number.MAX_SAFE_INTEGER;
  const parts: { readonly type: string; readonly xml: LazyXml }[] = [];
  for (const { name, type } of typed.filter((p) => wanted.test(p.type)).sort((a, b) => place(a.name) - place(b.name))) {
    yield;
    const xml = read(name, decodePart);
    if (xml === null) return null;
    parts.push({ type, xml: kind === "presentation" ? xml.inOfficeNames(meter) : xml });
  }
  return { kind, parts };
}
