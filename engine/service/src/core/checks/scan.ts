// One pass over every XML part of a package for the facts the hard checks compare: ids by kind, relationship
// references, unclosed markers and unbound prefixes. The revisions are the registry's (core/revisions/registry). A check states only what the
// draft has and the base lacks, so a defect the file arrived with is never charged to the turn.
import type { CheckStatement, OpenDocument } from "@agentic-office/contracts";
import { atOnce, type Steps } from "@agentic-office/contracts/turns";
import type { PartName } from "@agentic-office/types";
import { REVISION_ELEMENTS } from "../revisions/registry/index.ts";
import { packageParts, relationshipsOf, type PackagePart } from "../opc/index.ts";
import { attr, namedSteps, tally, type Named } from "../wml/index.ts";
import { attributesOf, tagName } from "../xml/index.ts";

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

/** `of`: the kind and the id, "para|0A1B2C3D". */
function count(ids: Map<string, Map<string, number>>, of: string, times: number): void {
  const at = of.indexOf("|");
  const [kind, id] = [of.slice(0, at), of.slice(at + 1)];
  let m = ids.get(kind);
  if (m === undefined) ids.set(kind, (m = new Map()));
  m.set(id, (m.get(id) ?? 0) + times);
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

const PAIRS: ReadonlyMap<string, string> = new Map([
  ["w:commentRangeStart", "open|comment_range"],
  ["w:commentRangeEnd", "close|comment_range"],
  ["w:bookmarkStart", "open|bookmark"],
  ["w:bookmarkEnd", "close|bookmark"],
]);
const FIELD: Readonly<Record<string, string>> = { begin: "open|field|", end: "close|field|" };

/** What an element says for the scan, its id last, which may hold any sign: "id|para|0A1B2C3D". */
const facts = tally((n, i, say) => {
  const name = n.name[i] ?? "";
  if (hasUnbound(n, i, false)) say("unbound");
  if (hasUnbound(n, i, true)) say("unbound|any");
  if (REVISION_ELEMENTS.has(name)) say(`id|revision|${attr(n, i, "w", "id") ?? ""}`);
  const idOf = ID_OF.get(name);
  const id = idOf === undefined ? undefined : attr(n, i, idOf[1], idOf[2]);
  if (idOf !== undefined && id !== undefined) {
    say(`id|${idOf[0]}|${id}`);
    const limit = LIMIT[idOf[0]];
    if (limit !== undefined && /^[0-9A-Fa-f]{1,8}$/u.test(id) && Number.parseInt(id, 16) >= limit) say(`past|${idOf[0]}|${id}`);
  }
  // Each r: attribute names a relationship of the part; an empty one names none, as PowerPoint writes on a link to the
  // next slide and on the shapes of a diagram's layout.
  for (const a of attributesOf(n.t, i)) {
    const colon = a.name.indexOf(":");
    if (colon === -1 || n.scope[i]?.get(a.name.slice(0, colon)) !== "r") continue;
    const rel = attr(n, i, "r", a.name.slice(colon + 1)) ?? "";
    if (rel !== "") say(`rel|${rel}`);
  }
  const pair = PAIRS.get(name);
  if (pair !== undefined) say(`${pair}|${attr(n, i, "w", "id") ?? ""}`);
  const field = name === "w:fldChar" ? FIELD[attr(n, i, "w", "fldCharType") ?? ""] : undefined;
  if (field !== undefined) say(field);
});

function* scanPart(doc: OpenDocument, { name: part, contentType }: PackagePart, n: Named, into: MutableScan): Steps<void> {
  const rels = new Set(relationshipsOf(doc, part).map((r) => r.id));
  const all = yield* facts.steps(n);
  if (all.has(ANY_XML.test(contentType ?? "") ? "unbound|any" : "unbound")) into.unbound.add(part);
  for (const [fact, times] of all) {
    const at = fact.indexOf("|");
    const [what, of] = [fact.slice(0, at), fact.slice(at + 1)];
    if (what === "id") count(into.ids, of, times);
    else if (what === "past") into.outOfRange.add(of);
    else if (what === "rel" && !rels.has(of)) into.broken.add(`${part}|${of}`);
    else if (what === "open" && times > (all.get(`close|${of}`) ?? 0)) into.unclosed.add(of === "field|" ? `field|${part}` : of);
  }
}

interface MutableScan {
  readonly ids: Map<string, Map<string, number>>;
  readonly broken: Set<string>;
  readonly unclosed: Set<string>;
  readonly unbound: Set<PartName>;
  readonly outOfRange: Set<string>;
}

export const scan = (doc: OpenDocument): Scan => cache.get(doc) ?? atOnce(scanSteps(doc));

/** As scan, in steps. */
export function* scanSteps(doc: OpenDocument): Steps<Scan> {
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
    yield* scanPart(doc, part, yield* namedSteps(part.xml.tokens), out);
  }
  cache.set(doc, out);
  return out;
}
