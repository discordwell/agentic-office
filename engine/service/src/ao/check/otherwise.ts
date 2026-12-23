// Whether two versions of an office file differ in more than what a program writes otherwise each time it saves one:
// asked where no line tells what changed between them. Where most of the parts are byte for byte as they were, the same
// program wrote both, and whatever else differs somebody changed. Where another program wrote every part anew, only what
// a person sets and programs hand on counts (HANDED_ON), and with LibreOffice always: it moves a drawing by a hair each
// time, and adds styles.
import type { OpenDocument } from "@agentic-office/contracts";
import type { PartName } from "@agentic-office/types";
import { DEFAULT_LIMITS, openPackage, packageParts, partBytes, partKey, partStamp, partXml, relationshipsOf, samePart, usedParts, type PackageKind } from "../../core/opc/index.ts";
import { attributesOf, childElements, decodeText, isElement, localName, prefixOf, tagName, TOKEN, tokenText, type XmlTokens } from "../../core/xml/index.ts";

const KINDS: readonly PackageKind[] = ["wordprocessing", "spreadsheet", "presentation"];
/** Parts that hold who saved a file and when, how a program showed it last, what it reckons anew, and looks that its cells name. */
const OWN = /^\/(?:docProps|customXml|package)\/|\/_rels\/|^\/\[Content_Types\]|\/(?:presProps|viewProps|tableStyles|webSettings|settings|fontTable|calcChain|metadata|people|revisionInfo|changesInfo\d*)\.\w+$|^\/xl\/styles\.xml$|\.(?:bin|vml)$/iu;
const EMBEDDED = /\/embeddings\/[^/]+\.(?:xls|doc|ppt)[xm]$/iu;
/** Elements that a program puts in or leaves out as it saves, with all they hold. */
const PASSED: ReadonlySet<string> = new Set([
  ...["extLst", "Fallback", "proofErr", "lastRenderedPageBreak", "endParaRPr", "bookmarkStart", "bookmarkEnd"],
  ...["selection", "workbookView", "calcPr", "fileVersion", "revisionPtr", "workbookPr", "dimension", "fld", "legacyDrawing"],
]);
/** Attributes that a program numbers, stamps and scrolls anew. */
const STAMPS = /^(?:rsid\w*|id|uid|paraId|textId|dirty|err|lang|altLang|noProof|smtClean|tabSelected|topLeftCell|activePane|zoomScale\w*|Ignorable|space|refreshed\w+|spans|dyDescent|shapeId)$/u;

/** One thing a part says: "off@x" with "914400", "t" with "Pay", "row" with "". */
interface Said {
  readonly key: string;
  readonly value: string;
}

/** What an XML part says, element by element, with their attributes by name; null where it cannot be read. */
function saidIn(doc: OpenDocument, part: PartName): Said[] | null {
  const read = partXml(doc, part);
  if (read?.ok !== true) return null;
  const t: XmlTokens = read.xml.tokens;
  const rels = new Map(relationshipsOf(doc, part).map((r) => [r.id, r] as const));
  const nameOf = (i: number): string => localName(tagName(t, i));
  const out: Said[] = [];
  /** Whether the text is what a field of Word shows, which it reckons anew. */
  let field = false;
  for (let i = t.root; i < t.count; i++) {
    const el = t.parent[i] ?? -1;
    if (t.kind[i] === TOKEN.text && el !== -1) {
      const value = decodeText(tokenText(t, i)).replace(/\s+/gu, " ").trim();
      if (value !== "" && !field) out.push({ key: nameOf(el), value });
    }
    if (!isElement(t, i)) continue;
    const name = nameOf(i);
    // A cell's value that its formula gives follows from others.
    if (PASSED.has(name) || (name === "v" && childElements(t, el).some((c) => nameOf(c) === "f"))) {
      i = Math.max(i, t.pair[i] ?? i);
      continue;
    }
    const attrs = attributesOf(t, i).flatMap((a): Said[] => {
      const [prefix, local] = [prefixOf(a.name), localName(a.name)];
      const value = decodeText(a.raw);
      if (name === "fldChar" && local === "fldCharType") field = value === "separate";
      const to = prefix === "r" ? rels.get(value) : undefined;
      if (to !== undefined) return to.part === null ? [{ key: `${name}@link`, value: to.target }] : /\/media\//u.test(to.part) ? [{ key: `${name}@media`, value: partStamp(doc, to.part) ?? "" }] : [];
      return a.name.startsWith("xmlns") || STAMPS.test(local) ? [] : [{ key: `${name}@${local}`, value }];
    });
    out.push({ key: name, value: "" }, ...attrs.toSorted((a, b) => (a.key < b.key ? -1 : 1)));
  }
  return out;
}

/** The parts of a file that hold what a person sees of it. */
function shownParts(doc: OpenDocument): PartName[] {
  const used = usedParts(doc);
  return packageParts(doc).map((p) => p.name).filter((n) => !OWN.test(n) && used.has(partKey(n)));
}

/** What a kind of part says, by its name less its number, that a person sets and that programs hand on when they save another's file. */
interface HandedOn {
  readonly part: RegExp;
  /** Said as often after a save as before it. */
  readonly counted: RegExp;
  /** Said more often or less by some programs, which write out what goes without saying: compared where it is not. */
  readonly valued: RegExp;
}
const HANDED_ON: readonly HandedOn[] = [
  {
    part: /^slide$/u,
    counted: /^(?:sld@show|blip@media|sp|pic|graphicFrame|cxnSp|tbl|tr|tc|hlinkClick@link|transition@adv\w+)$/u,
    valued: /^(?:off@[xy]|ext@cx|xfrm@(?:rot|flip[HV])|tr@h|gridCol@w|prstGeom@prst|(?:srgb|scheme)Clr@val|pPr@lvl|cTn@(?:presetID|presetClass|dur)|cNvPr@descr)$/u,
  },
  { part: /^notesSlide$/u, counted: /^t$/u, valued: /^$/u },
  { part: /^chart$/u, counted: /^(?:ser|barDir@val|grouping@val|\w+Chart)$/u, valued: /^(?:t|(?:legendPos|delete|gapWidth|srgbClr|schemeClr|min|max)@val)$/u },
  {
    part: /^document$/u,
    counted: /^(?:pgSz@[wh]|pgMar@(?:top|bottom|left|right)|p|tbl|tr|tc|tblStyle@val|blip@media)$/u,
    valued: /^(?:jc@val|color@val|shd@fill|spacing@(?:before|after|line)|ind@(?:left|right|hanging|firstLine)|checked@val|gridSpan@val|(?:ins|del)@author|tab@pos)$/u,
  },
  { part: /^workbook$/u, counted: /^(?:sheet@(?:name|state)|definedName@name)$/u, valued: /^$/u },
  {
    part: /^sheet$/u,
    counted: /^(?:row@hidden|mergeCell@ref|pane@(?:[xy]Split|state)|pageSetup@orientation|col@hidden|tabColor@rgb)$/u,
    valued: /^(?:cfRule@type|formula1?|dataValidation@(?:type|sqref)|autoFilter@ref|pageMargins@(?:top|bottom|left|right))$/u,
  },
  { part: /^comments$/u, counted: /^(?:comment|comment@ref|comment@author|t)$/u, valued: /^$/u },
];
/** What some programs write out and others leave unsaid. */
const UNSAID: ReadonlySet<string> = new Set(["sheet@state visible", "pane@xSplit 0", "pane@ySplit 0", "row@hidden 0", "row@hidden false", "col@hidden 0", "col@hidden false", "sld@show 1", "sld@show true", "pageSetup@orientation portrait", "pageSetup@orientation default"]);

/** How far two numbers part that are one, written by two programs: a twentieth of an inch in a drawing's units, a hair in others. */
const DRAWN = /^(?:off|ext|tr|gridCol)@/u;
const near = (key: string, a: string, b: string): boolean => {
  if (a.toLowerCase() === b.toLowerCase()) return true;
  const [m = NaN, n = NaN] = [a, b].map((x) => (x === "" ? NaN : x === "true" ? 1 : x === "false" ? 0 : Number(x)));
  return Math.abs(m - n) <= (DRAWN.test(key) ? 45_720 : Math.max(Math.abs(m), Math.abs(n)) * 1e-6);
};

/** What the parts of a file hand on, by the kind of part and the key. */
function handedOn(doc: OpenDocument, parts: readonly PartName[]): ReadonlyMap<string, readonly string[]> {
  const out = new Map<string, string[]>();
  for (const part of parts) {
    const kind = part.replace(/^.*\//u, "").replace(/\d*\.xml$/u, "").replace(/^comment$/u, "comments");
    const of = HANDED_ON.find((h) => h.part.test(kind));
    for (const { key, value } of of === undefined ? [] : (saidIn(doc, part) ?? [])) {
      const sort = of?.counted.test(key) === true ? "counted" : of?.valued.test(key) === true ? "valued" : null;
      if (sort === null || UNSAID.has(`${key} ${value}`) || (key === "definedName@name" && value.startsWith("_xlnm"))) continue;
      const at = `${sort} ${kind} ${key}`;
      const had = out.get(at);
      if (had === undefined) out.set(at, [value]);
      else had.push(value);
    }
  }
  return out;
}

const isLibre = (doc: OpenDocument): boolean => packageParts(doc).some((p) => p.name === "/docProps/app.xml" && (p.xml?.text.includes("LibreOffice") ?? false));
const byNumber = (a: string, b: string): number => Number(a) - Number(b) || (a < b ? -1 : a > b ? 1 : 0);

/** That one of two versions has a part the other has not. */
const PARTS = "parts";
/** Whether what the parts of two versions hand on under one key is the same, as far as it can be told. */
function handsOn(key: string, was: ReadonlyMap<string, readonly string[]>, now: ReadonlyMap<string, readonly string[]>): boolean {
  const [x, y] = [was, now].map((m) => (m.get(key) ?? []).toSorted(byNumber)) as [string[], string[]];
  return x.length === y.length ? x.every((v, k) => near(key.replace(/^.* /u, ""), v, y[k] ?? "")) : !key.startsWith("counted");
}

/** Where two versions of a package differ beyond a save, one after the other: a part, or a kind of part and what it says. */
function* placesApart(a: OpenDocument, b: OpenDocument): Generator<{ readonly part: PartName } | { readonly key: string }> {
  const [olds, news] = [shownParts(a), shownParts(b)];
  const old = new Set<string>(olds.map(partKey));
  const both = news.filter((n) => old.has(partKey(n)));
  const apart = both.filter((n) => !samePart(a, b, n));
  if (apart.length * 2 <= both.length && !isLibre(b)) {
    if (olds.length !== news.length || both.length !== news.length) yield { key: PARTS };
    for (const part of apart) if (isApart(a, b, part)) yield { part };
    return;
  }
  const [was, now] = [handedOn(a, olds), handedOn(b, news)];
  for (const key of new Set([...was.keys(), ...now.keys()])) if (!handsOn(key, was, now)) yield { key };
}

/** Whether two versions of a package differ beyond a save. */
export const otherwise = (a: OpenDocument, b: OpenDocument): boolean => placesApart(a, b).next().done !== true;

/** Whether something in which `b` differs from `a`, the version before, stands in `c`, the one after, as `a` has it. */
export function setBackIn(a: OpenDocument, b: OpenDocument, c: OpenDocument): boolean {
  const [had, has] = [a, c].map(shownParts) as [PartName[], PartName[]];
  const names = new Set<string>(has.map(partKey));
  const [was, now] = [handedOn(a, had), handedOn(c, has)];
  return placesApart(a, b).some((x) => {
    if ("part" in x) return names.has(partKey(x.part)) && (samePart(a, c, x.part) || !isApart(a, c, x.part));
    return x.key === PARTS ? had.length === has.length && had.every((n) => names.has(partKey(n))) : was.get(x.key)?.length === now.get(x.key)?.length && handsOn(x.key, was, now);
  });
}

/** Whether a part that both files hold says something else in the second; a file inside it, whether that one does. */
function isApart(a: OpenDocument, b: OpenDocument, part: PartName): boolean {
  if (EMBEDDED.test(part)) {
    const [x, y] = [a, b].map((doc) => {
      const bytes = partBytes(doc, part);
      const inner = bytes?.ok === true ? openPackage(bytes.bytes, DEFAULT_LIMITS, KINDS) : null;
      return inner?.ok === true ? inner.doc : null;
    });
    return x == null || y == null || otherwise(x, y);
  }
  // A picture is told by what shows it.
  if (/\/media\//u.test(part)) return false;
  const [x, y] = [saidIn(a, part), saidIn(b, part)];
  return x === null || y === null || x.length !== y.length || x.some(({ key, value }, k) => key !== y[k]?.key || value !== y[k]?.value);
}
