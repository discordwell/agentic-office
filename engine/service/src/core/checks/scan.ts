// One pass over every XML part of a package for the facts the hard checks compare: ids by kind, relationship
// references, unclosed markers and unbound prefixes. The revisions are the registry's (core/revisions/registry). A check states only what the
// draft has and the base lacks, so a defect the file arrived with is never charged to the turn.
import type { CheckStatement, OpenDocument } from "@agentic-office/contracts";
import type { PartName } from "@agentic-office/types";
import { REVISION_ELEMENTS } from "../revisions/registry/index.ts";
import { packageParts, relationshipsOf, type PackagePart } from "../opc/index.ts";
import { attr, nameElements, type Named } from "../wml/index.ts";
import { attributesOf, tagName, TOKEN } from "../xml/index.ts";

export interface Scan {
  /** Each id kind's ids, with how often each occurs. */
  readonly ids: ReadonlyMap<string, ReadonlyMap<string, number>>;
  /** "part|rel" for each relationship reference that does not resolve. */
  readonly broken: ReadonlySet<string>;
  /** "marker|id" for each marker opened and never closed. */
  readonly unclosed: ReadonlySet<string>;
  /** Parts with an element or attribute prefix that no xmlns binds, or an element of Office's own part in no namespace. */
  readonly unbound: ReadonlySet<PartName>;
  /** "para|ID" and "durable|ID" for each w14:paraId and w16cid:durableId at or above Word's limit. */
  readonly outOfRange: ReadonlySet<string>;
}

type IdKind = Extract<CheckStatement, { kind: "package.duplicate_id" }>["idKind"];
const ID_OF: ReadonlyMap<string, readonly [IdKind, string, string]> = new Map([
  ["w:bookmarkStart", ["bookmark", "w", "id"]],
  ["w:comment", ["comment", "w", "id"]],
  ["wp:docPr", ["drawing", "", "id"]],
  ["w:p", ["para", "w14", "paraId"]],
  ["w16cid:commentId", ["durable", "w16cid", "durableId"]],
]);
/** The first value Word refuses, for the hex ids it limits. */
const LIMIT: Partial<Record<IdKind, number>> = { para: 0x80000000, durable: 0x7fffffff };

const cache = new WeakMap<OpenDocument, Scan>();

function count(ids: Map<string, Map<string, number>>, kind: string, id: string): void {
  let m = ids.get(kind);
  if (m === undefined) ids.set(kind, (m = new Map()));
  m.set(id, (m.get(id) ?? 0) + 1);
}

/** A part of the type any XML has, as an item of customXml: whose data it is, it needs no namespace. */
const ANY_XML = /^(?:application|text)\/xml$/iu;

/** `any`: an element without a prefix may stand in no namespace. */
function hasUnbound(n: Named, i: number, any: boolean): boolean {
  if (n.name[i]?.startsWith("?:") === true && !(any && !tagName(n.t, i).includes(":"))) return true;
  const scope = n.scope[i];
  return attributesOf(n.t, i).some((a) => {
    const colon = a.name.indexOf(":");
    if (colon === -1) return false;
    const prefix = a.name.slice(0, colon);
    return prefix !== "xmlns" && scope?.get(prefix) === undefined;
  });
}

interface Markers {
  readonly open: Map<string, number>;
  fields: number;
}

const PAIRS: ReadonlyMap<string, readonly [string, number]> = new Map([
  ["w:commentRangeStart", ["comment_range", 1]],
  ["w:commentRangeEnd", ["comment_range", -1]],
  ["w:bookmarkStart", ["bookmark", 1]],
  ["w:bookmarkEnd", ["bookmark", -1]],
]);

function marker(n: Named, i: number, name: string, m: Markers): void {
  const id = attr(n, i, "w", "id") ?? "";
  const p = PAIRS.get(name);
  if (p !== undefined) {
    const k = `${p[0]}|${id}`;
    m.open.set(k, (m.open.get(k) ?? 0) + p[1]);
  }
  if (name === "w:fldChar") {
    const type = attr(n, i, "w", "fldCharType");
    if (type === "begin") m.fields++;
    if (type === "end") m.fields--;
  }
}

/** The id kinds an element carries, a revision's w:id among them. */
function element(n: Named, i: number, name: string, into: MutableScan): void {
  if (REVISION_ELEMENTS.has(name)) count(into.ids, "revision", attr(n, i, "w", "id") ?? "");
  const idOf = ID_OF.get(name);
  const id = idOf === undefined ? undefined : attr(n, i, idOf[1], idOf[2]);
  if (idOf === undefined || id === undefined) return;
  count(into.ids, idOf[0], id);
  const limit = LIMIT[idOf[0]];
  if (limit !== undefined && /^[0-9A-Fa-f]{1,8}$/u.test(id) && Number.parseInt(id, 16) >= limit)
    into.outOfRange.add(`${idOf[0]}|${id}`);
}

/** Each r: attribute names a relationship of the part; an empty one names none, as PowerPoint writes on a link to the
 *  next slide and on the shapes of a diagram's layout. */
function references(
  n: Named,
  i: number,
  part: PartName,
  rels: ReadonlySet<string>,
  into: MutableScan,
): void {
  for (const a of attributesOf(n.t, i)) {
    const colon = a.name.indexOf(":");
    if (colon === -1 || n.scope[i]?.get(a.name.slice(0, colon)) !== "r") continue;
    const rel = attr(n, i, "r", a.name.slice(colon + 1)) ?? "";
    if (rel !== "" && !rels.has(rel)) into.broken.add(`${part}|${rel}`);
  }
}

function scanPart(doc: OpenDocument, { name: part, contentType }: PackagePart, n: Named, into: MutableScan): void {
  const rels = new Set(relationshipsOf(doc, part).map((r) => r.id));
  const m: Markers = { open: new Map(), fields: 0 };
  const any = ANY_XML.test(contentType ?? "");
  for (let i = 0; i < n.t.count; i++) {
    const kind = n.t.kind[i];
    if (kind !== TOKEN.start && kind !== TOKEN.empty) continue;
    const name = n.name[i] ?? "";
    if (hasUnbound(n, i, any)) into.unbound.add(part);
    element(n, i, name, into);
    references(n, i, part, rels, into);
    marker(n, i, name, m);
  }
  for (const [k, open] of m.open) if (open > 0) into.unclosed.add(k);
  if (m.fields > 0) into.unclosed.add(`field|${part}`);
}

interface MutableScan {
  readonly ids: Map<string, Map<string, number>>;
  readonly broken: Set<string>;
  readonly unclosed: Set<string>;
  readonly unbound: Set<PartName>;
  readonly outOfRange: Set<string>;
}

export function scan(doc: OpenDocument): Scan {
  const hit = cache.get(doc);
  if (hit !== undefined) return hit;
  const out: MutableScan = {
    ids: new Map(),
    broken: new Set(),
    unclosed: new Set(),
    unbound: new Set(),
    outOfRange: new Set(),
  };
  for (const part of packageParts(doc)) {
    if (part.xml === null || part.name.endsWith(".rels")) continue;
    scanPart(doc, part, nameElements(part.xml.tokens), out);
  }
  cache.set(doc, out);
  return out;
}
