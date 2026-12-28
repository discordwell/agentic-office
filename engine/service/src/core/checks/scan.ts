// One pass over every XML part of a package for the facts the hard checks compare: ids by kind, relationship
// references, unclosed markers and unbound prefixes. The revisions are the registry's (core/revisions/registry). A check states only what the
// draft has and the base lacks, so a defect the file arrived with is never charged to the turn.
import type { CheckStatement, OpenDocument } from "@agentic-office/contracts";
import type { Steps } from "@agentic-office/contracts/turns";
import type { PartName } from "@agentic-office/types";
import { REVISION_ELEMENTS } from "../revisions/registry/index.ts";
import { packageParts, relationshipsOf, type PackagePart } from "../opc/index.ts";
import { attr, factsBetween, namedSteps, nameElements, tally, type Facts, type Named } from "../wml/index.ts";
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
const saidBy: Facts = (n, i, say) => {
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
};
const facts = tally(saidBy);

function scanPart(doc: OpenDocument, { name: part, contentType }: PackagePart, all: Told, only: ReadonlySet<string> | null, into: MutableScan): void {
  const rels = new Set(relationshipsOf(doc, part).map((r) => r.id));
  if (all.has(ANY_XML.test(contentType ?? "") ? "unbound|any" : "unbound")) into.unbound.add(part);
  for (const [fact, times] of only === null ? all : [...only].flatMap((f) => (all.has(f) ? [[f, all.get(f) ?? 0] as const] : []))) {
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

/** What a part's elements say, each with how often. */
type Told = ReadonlyMap<string, number>;
const told = (doc: OpenDocument): { readonly part: PackagePart; readonly n: Named }[] =>
  packageParts(doc).flatMap((part) => (part.xml === null || part.name.endsWith(".rels") ? [] : [{ part, n: nameElements(part.xml.tokens) }]));

/** The facts that one part, or none, says more or less often than another. */
function between(a: Named | undefined, b: Named | undefined): Iterable<string> {
  const known = a === undefined || b === undefined ? null : factsBetween(saidBy, a, b);
  if (known !== null) return known;
  const [x, y] = [a, b].map((n): Told => (n === undefined ? new Map() : facts(n))) as [Told, Told];
  return new Set([...x.keys(), ...y.keys()].filter((fact) => x.get(fact) !== y.get(fact)));
}
/** A start's fact and its end's: whether a marker is closed hangs on both. */
const ends = (fact: string): readonly string[] => {
  const of = fact.slice(fact.indexOf("|") + 1);
  return /^(?:open|close)\|/u.test(fact) ? [`open|${of}`, `close|${of}`] : [fact];
};

/** What a part of one package says otherwise, or more or less often, than the same part of the other: all the rest scans alike. */
export function factsApart(base: OpenDocument, draft: OpenDocument): Set<string> {
  const out = new Set<string>();
  const was = new Map(told(base).map((x) => [x.part.name, x.n]));
  const now = new Map(told(draft).map((x) => [x.part.name, x.n]));
  for (const name of new Set([...was.keys(), ...now.keys()])) {
    const [a, b] = [was.get(name), now.get(name)];
    const [r, s] = [base, draft].map((doc) => relationshipsOf(doc, name).map((x) => x.id).join("\n"));
    for (const fact of between(a, b)) for (const f of ends(fact)) out.add(f);
    if (r !== s) for (const n of [a, b]) for (const fact of n === undefined ? [] : facts(n).keys()) if (fact.startsWith("rel|")) out.add(fact);
  }
  return out;
}

/** Counts what the elements of a package's parts say, in steps, for the scans of it. */
export function* scanSteps(doc: OpenDocument): Steps<void> {
  for (const part of packageParts(doc)) if (part.xml !== null && !part.name.endsWith(".rels")) yield* facts.steps(yield* namedSteps(part.xml.tokens));
}

/** `only`: the facts to scan for, all of them where it is null. */
export function scan(doc: OpenDocument, only: ReadonlySet<string> | null = null): Scan {
  const hit = only === null ? cache.get(doc) : undefined;
  if (hit !== undefined) return hit;
  const out: MutableScan = {
    ids: new Map(),
    broken: new Set(),
    unclosed: new Set(),
    unbound: new Set(),
    outOfRange: new Set(),
  };
  for (const { part, n } of told(doc)) scanPart(doc, part, facts(n), only, out);
  if (only === null) cache.set(doc, out);
  return out;
}
