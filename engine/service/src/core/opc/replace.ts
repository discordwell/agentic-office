// replaceParts, the patch writer at the package level.
import type { OpenDocument, PackageRefusal } from "@agentic-office/contracts";
import { encodeXmlText, UTF8 } from "../xml/codec.ts";
import { workMeter, type WorkMeter } from "../xml/meter.ts";
import type { Pieced } from "../xml/pieces.ts";
import {
  CONTENT_TYPES_PART,
  contentTypeOf,
  parseContentTypes,
  type ContentTypes,
} from "./content-types.ts";
import {
  assemble,
  decodeEntry,
  isFolder,
  isXmlPart,
  lastPacked,
  model,
  refuse,
  type PackageModel,
  type PackageResult,
  type PartEdit,
  type Slot,
} from "./package.ts";
import { piecedData, wholeData } from "./part-data.ts";
import { itemNameOf, itemNameProblem, partKey } from "./part-name.ts";
import { decodePart, readPart, type LazyRead, type LazyXml } from "./xml-part.ts";

interface Edited {
  readonly slots: Slot[];
  readonly index: Map<string, number>;
  /** The slots whose bytes the edits replaced or added, each with its text, whole or in pieces, where that was given. */
  readonly edited: ReadonlyMap<number, string | Pieced | null>;
}
type Refused = { readonly ok: false; readonly refusal: PackageRefusal };

/** The slots with each edit's bytes in place. An edit that leaves an untouched part's text as it was is skipped. */
function withEdits(m: PackageModel, edits: readonly PartEdit[]): Edited | Refused {
  const slots = [...m.slots];
  const index = new Map(m.index);
  const edited = new Map<number, string | Pieced | null>();
  for (const edit of edits) {
    const key = partKey(edit.part);
    const at = index.get(key);
    const old = at === undefined ? undefined : slots[at];
    const text = "text" in edit ? edit.text : "pieced" in edit ? edit.pieced : null;
    if (typeof text === "string" && old?.part.xml?.text === text && old.data === null) continue;
    const encoding = old?.part.xml?.encoding ?? UTF8;
    const data =
      "pieced" in edit
        ? piecedData(edit.pieced, encoding)
        : wholeData("text" in edit ? encodeXmlText(edit.text, encoding) : new Uint8Array(edit.bytes), old === undefined ? null : lastPacked(old));
    if (data.length > m.limits.maxPartBytes)
      return refuse(
        "too_large",
        `${edit.part} would hold ${data.length} bytes, above the limit of ${m.limits.maxPartBytes}`,
      );
    if (at === undefined || old === undefined) {
      const problem = itemNameProblem(itemNameOf(edit.part));
      if (problem !== null) return { ok: false, refusal: problem };
      index.set(key, slots.length);
      edited.set(slots.length, null);
      slots.push({ part: { name: edit.part, contentType: null, xml: null }, entry: null, data });
    } else {
      slots[at] = { ...old, data };
      edited.set(at, text);
    }
  }
  return { slots, index, edited };
}

/** The content types after the edits: the package's own unless the edits rewrote them. */
function typesAfter(
  m: PackageModel,
  e: Edited,
  meter: WorkMeter,
): { readonly types: ContentTypes; readonly at: number | undefined } | Refused {
  const at = e.index.get(partKey(CONTENT_TYPES_PART));
  if (at === undefined || !e.edited.has(at)) return { types: m.types, at };
  const r = readPart(CONTENT_TYPES_PART, e.slots[at]?.data?.bytes ?? new Uint8Array(0), meter);
  if (!r.ok) return r;
  const parsed = parseContentTypes(r.xml.tokens);
  if (!parsed.ok) return refuse("xml_malformed", `${CONTENT_TYPES_PART}: ${parsed.detail}`);
  return { types: parsed.types, at };
}

/**
 * A slot's XML as its new content type reads it. An edited XML part is tokenized again, so it must be well formed.
 * `text`: that of a part edited by its text, whole or in pieces.
 */
function xmlOf(
  s: Slot,
  edited: boolean,
  text: string | Pieced | null,
  contentType: string | null,
  m: PackageModel,
  meter: WorkMeter,
): { readonly ok: true; readonly xml: LazyXml | null } | Refused {
  if (!isXmlPart(s.part.name, contentType)) return { ok: true, xml: null };
  if (!edited && s.part.xml !== null) return { ok: true, xml: s.part.xml };
  const old = s.part.xml;
  const again = text === null || old === null ? null : typeof text === "string" ? old.withText(text, meter) : old.withPieces(text, meter);
  if (again !== null) return { ok: true, xml: again };
  const r: LazyRead =
    s.data !== null
      ? readPart(s.part.name, s.data.bytes, meter)
      : s.entry !== null
        ? decodeEntry(s.entry, s.part.name, m.limits, meter, decodePart)
        : refuse("missing_part", `${s.part.name} has no content`);
  return r.ok && old !== null ? { ok: true, xml: old.before(r.xml) } : r;
}

/**
 * New content for some parts, every other part untouched. An edit that leaves a part's text as it was changes
 * nothing. Each edited XML part is tokenized again, so no edit can save a part that is not well-formed; such an
 * edit is refused, and so is one that breaks the content types or relationships.
 */
export function replaceParts(
  doc: OpenDocument,
  edits: readonly PartEdit[],
  meter: WorkMeter = workMeter(),
): PackageResult {
  const m = model(doc);
  const e = withEdits(m, edits);
  if ("ok" in e) return e;
  if (e.edited.size === 0) return { ok: true, doc };
  if (e.slots.length > m.limits.maxEntries)
    return refuse(
      "too_large",
      `${e.slots.length} entries, above the limit of ${m.limits.maxEntries}`,
    );
  const t = typesAfter(m, e, meter);
  if ("ok" in t) return t;
  const slots = e.slots;
  for (const [k, s] of slots.entries()) {
    const edited = e.edited.has(k);
    if ((!edited && t.types === m.types) || isFolder(s)) continue;
    const contentType = k === t.at ? null : contentTypeOf(t.types, s.part.name);
    if (!edited && contentType === s.part.contentType) continue;
    const r = xmlOf(s, edited, e.edited.get(k) ?? null, contentType, m, meter);
    if (!r.ok) return r;
    slots[k] = { ...s, part: { name: s.part.name, contentType, xml: r.xml } };
  }
  const container = { comment: m.comment, trailing: m.trailing, limits: m.limits };
  return assemble(slots, t.types, container, [m.kind], meter);
}

/**
 * The package without these parts, every other entry untouched. The caller first removes what reaches them, their
 * relationships and content-type overrides, with replaceParts.
 */
export function withoutParts(
  doc: OpenDocument,
  names: readonly string[],
  meter: WorkMeter = workMeter(),
): PackageResult {
  const m = model(doc);
  const gone = new Set(names.map(partKey));
  const slots = m.slots.filter((s) => isFolder(s) || !gone.has(partKey(s.part.name)));
  if (slots.length === m.slots.length) return { ok: true, doc };
  const container = { comment: m.comment, trailing: m.trailing, limits: m.limits };
  return assemble(slots, m.types, container, [m.kind], meter);
}
