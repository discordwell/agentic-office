// A page list written as a whole new file: each listed page from the file itself or from an attached file, in order,
// turned on top of its own turn, under one new page tree, with the notes, form fields, links and bookmarks of its
// pages, and every source's facts for the receipt. No renderer and no other tool: the object layer's values and its
// whole-file writer. The file itself keeps its catalog and object numbers; a new file has neither.
import type { PagesFacts, PagesFileFacts } from "@agentic-office/contracts";
import type { FileId, ListedPage, ObjRef, PageTurn } from "@agentic-office/types";
import {
  dictOf,
  pdfArray,
  pdfDict,
  pdfName,
  pdfNum,
  pdfRef,
  refOf,
  refParts,
  wholeFile,
  withKey,
  type ObjectDoc,
  type PdfDict,
  type PdfValue,
} from "../objects/index.ts";
import { at, catalogOf, pageTree, resolve, type PageNode } from "../read/index.ts";
import { aboutOf, infoOf, type About } from "./about.ts";
import { catalogLeft, formOf, langOf, newCatalog, ownCatalog } from "./catalog.ts";
import { copier, numbersFrom, type Copier, type Numbers, type Written } from "./copy.ts";
import { layerFacts, layersOf, type LayerPart } from "./layers.ts";
import { entriesNow, scriptNow, scriptsOn } from "./names.ts";
import { fieldTree, hasXfa, inTree, keptFields, type KeptFields } from "./fields.ts";
import { noNames, type TakenNames } from "./result-names.ts";
import { bookmarksOf, writeBookmarks, type Bookmarks } from "./outline.ts";
import { annotsOf, keptAnnots, linkInstead, pageDict, treeNodes, type PageCount } from "./page.ts";

export interface PagesSource {
  /** The name a receipt gives it: the file's name. */
  readonly name: string;
  readonly doc: ObjectDoc;
}

export interface PagesInput {
  /** The file the pages are written into, whose catalog and object numbers the result keeps; null for a new file. */
  readonly own: PagesSource | null;
  readonly attached: ReadonlyMap<FileId, PagesSource>;
  readonly pages: readonly ListedPage[];
}

/** `at`: the listed page's index. */
export type PagesRefusal =
  | { readonly why: "empty" }
  | { readonly why: "no_file"; readonly at: number; readonly file: string }
  | {
      readonly why: "no_page";
      readonly at: number;
      readonly file: string | null;
      readonly page: string;
      readonly count: number;
    }
  | { readonly why: "twice"; readonly at: number; readonly first: number };

export type PagesWritten =
  | { readonly ok: true; readonly bytes: Uint8Array; readonly facts: PagesFacts }
  | { readonly ok: false; readonly refusal: PagesRefusal };

/** A source of the result: "own" or the attached file's id. */
type Key = "own" | FileId;

interface Slot {
  readonly key: Key;
  readonly node: PageNode;
  readonly turn: PageTurn;
  /** The page's reference in the result. */
  to: ObjRef;
}

/** One source file: its pages, each to the result's page or null, and how its objects are copied. */
interface Part {
  readonly key: Key;
  readonly src: PagesSource;
  readonly nodes: readonly PageNode[];
  readonly pages: Map<ObjRef, ObjRef | null>;
}

interface Built {
  readonly copy: Copier;
  readonly kept: KeptFields;
  readonly dropped: ReadonlySet<ObjRef>;
  readonly signed: PagesFileFacts["signatures"];
  readonly unread: PagesFileFacts["unread"];
  readonly count: PageCount;
  marks: Bookmarks | null;
}

const partOf = (key: Key, src: PagesSource): Part => {
  const nodes = pageTree(src.doc);
  return { key, src, nodes, pages: new Map(nodes.map((n) => [n.ref, null])) };
};

function slotsOf(input: PagesInput, parts: Map<Key, Part>): Slot[] | PagesRefusal {
  if (input.pages.length === 0) return { why: "empty" };
  const seen = new Map<string, number>();
  const slots: Slot[] = [];
  for (const [i, listed] of input.pages.entries()) {
    const key: Key = "own" in listed ? "own" : listed.file;
    const src = key === "own" ? input.own : (input.attached.get(key) ?? null);
    if (src === null) return { why: "no_file", at: i, file: key === "own" ? "" : key };
    const part = parts.get(key) ?? partOf(key, src);
    parts.set(key, part);
    const node =
      "own" in listed ? part.nodes.find((n) => n.key === listed.own) : part.nodes[listed.page - 1];
    if (node === undefined) {
      const page = "own" in listed ? listed.own : String(listed.page);
      const file = key === "own" ? null : src.name;
      return { why: "no_page", at: i, file, page, count: part.nodes.length };
    }
    const first = seen.get(`${key}|${node.ref}`);
    if (first !== undefined) return { why: "twice", at: i, first };
    seen.set(`${key}|${node.ref}`, i);
    slots.push({ key, node, turn: listed.turn, to: node.ref });
  }
  return slots;
}

const put = (out: Map<number, Written>, ref: ObjRef, value: PdfValue): void => {
  const { num, gen } = refParts(ref);
  out.set(num, { num, gen, value });
};
const rootRef = (doc: ObjectDoc): ObjRef | null => refOf(dictOf(doc.trailer)?.get("Root") ?? null);
const hasTags = (doc: ObjectDoc): boolean => at(doc, catalogOf(doc), "StructTreeRoot") !== null;
const headerOf = (doc: ObjectDoc): number =>
  Number(/^%PDF-(\d\.\d)/u.exec(String.fromCharCode(...doc.bytes.subarray(0, 16)))?.[1] ?? "1.7");

/** A part's fields, signatures and copier, its fields renamed where `taken` has their names. */
function build(
  part: Part,
  slots: readonly Slot[],
  ctx: { readonly numbers: Numbers; readonly out: Map<number, Written>; readonly taken: TakenNames },
): Built {
  const doc = part.src.doc;
  const tree = fieldTree(doc);
  const onPages = new Set(
    slots
      .filter((s) => s.key === part.key)
      .flatMap((s) => annotsOf(doc, s.node).flatMap((a) => refOf(a) ?? [])),
  );
  const widgets = new Set(
    [...onPages].filter((w) => inTree(tree, w) && !tree.signedWidgets.has(w)),
  );
  const kept = keptFields(doc, tree, widgets, ctx.taken);
  const root = rootRef(doc);
  const pagesRoot = dictOf(catalogOf(doc))?.get("Pages") ?? null;
  const cut = new Set([...treeNodes(doc, pagesRoot), ...kept.cut, ...(root === null ? [] : [root])]);
  const instead = (r: ObjRef): PdfValue | null => kept.instead(r) ?? linkInstead(doc, r);
  const entries = (d: PdfDict): PdfDict => entriesNow(doc, d, kept.renames);
  const own = part.key === "own";
  const copy = copier({ doc, own, pages: part.pages, cut, instead, entries }, ctx.numbers, ctx.out);
  const signed = tree.signed
    .filter((f) => f.widgets.some((w) => onPages.has(w)))
    .map(({ field, signer }) => ({ field, signer }));
  const count = { notes: 0, links: 0, droppedLinks: 0 };
  // The scripts of a page and of its annotations that are no field's: a link's, a page's own.
  const unreadOn = (s: Slot): boolean =>
    [{ t: "dict", v: s.node.dict } as const, ...annotsOf(doc, s.node).filter((a) => !inTree(tree, refOf(a)))]
      .flatMap((v) => scriptsOn(doc, dictOf(resolve(doc, v)) ?? new Map()))
      .some((js) => !scriptNow(js, kept.renames).sure);
  const pages = slots.flatMap((s) =>
    s.key === part.key && unreadOn(s) ? [part.nodes.indexOf(s.node) + 1] : [],
  );
  const unread = { fields: kept.unread, pages };
  return { copy, kept, dropped: tree.signedWidgets, signed, unread, count, marks: null };
}

/** A part for its layers; a file brought in does not run what it runs on opening. */
const layerPart = (part: Part, b: Built): LayerPart => ({
  doc: part.src.doc,
  copy: b.copy,
  opens: part.key === "own" ? null : at(part.src.doc, catalogOf(part.src.doc), "OpenAction"),
});

/** `names`: the full names of the result's fields. */
function factsOf(part: Part, b: Built, same: boolean, names: ReadonlySet<string>): PagesFileFacts {
  const own = part.key === "own";
  const left = own ? { scripts: false, attachments: 0 } : catalogLeft(part.src.doc);
  return {
    file: own ? null : part.src.name,
    fields: b.kept.count,
    notes: b.count.notes,
    links: b.count.links,
    bookmarks: b.marks?.kept ?? 0,
    renamed: b.kept.renamed,
    unread: b.unread,
    apart: b.kept.apart.flatMap(({ field, of }) => {
      const read = (found: boolean): string[] => of.filter((n) => names.has(n.now) === found).map((n) => n.was);
      return [false, true].flatMap((found) =>
        read(found).length === 0 ? [] : [{ field, of: read(found), found }],
      );
    }),
    signatures: b.signed,
    droppedBookmarks: b.marks?.dropped ?? [],
    droppedLinks: b.count.droppedLinks,
    scripts: left.scripts,
    attachments: left.attachments,
    secondLayer: hasXfa(part.src.doc) && !(own && same),
    layers: layerFacts(layerPart(part, b)),
  };
}

/** One write's state: its parts, its slots and each part's copier, by key. */
interface Run {
  readonly own: Part | null;
  readonly parts: ReadonlyMap<Key, Part>;
  readonly slots: readonly Slot[];
  readonly built: ReadonlyMap<Key, Built>;
  /** The parts in the order of each one's first page. */
  readonly first: readonly Key[];
  /** The file's own part first, so none of its fields is renamed; then `first`. */
  readonly order: readonly Key[];
  /** The result holds the file's pages, each once, in their order. */
  readonly same: boolean;
  /** The file's tags stay: the result holds every page of the file and no other. */
  readonly tagged: boolean;
  readonly numbers: Numbers;
  readonly out: Map<number, Written>;
  /** The full names of the result's fields. */
  readonly names: ReadonlySet<string>;
}

/** The parts a receipt tells of: each in the order of its first page, then the file's own when none of its pages stayed. */
const told = (run: Run): Key[] => [...run.first, ...run.order.filter((k) => !run.first.includes(k))];

const each = <T>(run: Run, keys: readonly Key[], f: (part: Part, b: Built) => T): T[] =>
  keys.flatMap((k) => {
    const part = run.parts.get(k);
    const b = run.built.get(k);
    return part === undefined || b === undefined ? [] : [f(part, b)];
  });

/** Each listed page under `tree`, then the bookmarks of the pages kept; the bookmarks' root or null. */
function writeTree(run: Run, tree: ObjRef): ObjRef | null {
  for (const s of run.slots)
    each(run, [s.key], (part, b) => {
      const plan = { doc: part.src.doc, pages: part.pages, dropped: b.dropped };
      const annots = keptAnnots(plan, s.node, b.copy, b.count);
      const page = { parent: tree, turn: s.turn, tagged: run.tagged };
      put(run.out, s.to, pageDict(s.node, page, annots, b.copy));
    });
  put(
    run.out,
    tree,
    pdfDict([
      ["Type", pdfName("Pages")],
      ["Kids", pdfArray(run.slots.map((s) => pdfRef(s.to)))],
      ["Count", pdfNum(run.slots.length)],
    ]),
  );
  each(run, told(run), (part, b) => {
    b.marks = bookmarksOf(part.src.doc, part.pages, b.copy);
  });
  const items = each(run, run.first, (_, b) => b.marks?.items ?? []).flat();
  return writeBookmarks(items, run.numbers, run.out);
}

/** The one form of every part's kept fields, with the file's own second layer while its pages stay as they are. */
function writeForm(run: Run): ObjRef | null {
  const own = run.built.get("own");
  const doc = run.own?.src.doc;
  const xfa =
    doc === undefined || !run.same
      ? null
      : (dictOf(at(doc, catalogOf(doc), "AcroForm"))?.get("XFA") ?? null);
  const parts = each(run, run.order, (part, b) => ({
    doc: part.src.doc,
    copy: b.copy,
    kept: b.kept,
  }));
  const form = formOf(parts, xfa === null || own === undefined ? null : own.copy.value(xfa));
  if (form === null) return null;
  const ref = run.numbers.next();
  put(run.out, ref, form);
  return ref;
}

/** The file's own catalog, or a new file's. */
function catalogValue(run: Run, made: Parameters<typeof newCatalog>[0]): PdfValue {
  const { own, same, tagged } = run;
  const b = run.built.get("own");
  if (own !== null && b !== undefined)
    return ownCatalog({ doc: own.src.doc, copy: b.copy, pages: own.pages, same, tagged }, made);
  const lang = each(run, run.first, (part) => langOf(part.src.doc)).find((l) => l !== null);
  return newCatalog(made, lang ?? null);
}

/** The catalog, its layers last: they are the groups everything else written holds; its reference. */
function writeCatalog(run: Run, made: Parameters<typeof newCatalog>[0]): ObjRef {
  const ref = (run.own === null ? null : rootRef(run.own.src.doc)) ?? run.numbers.next();
  const catalog = catalogValue(run, made);
  const layers = run.same ? null : layersOf(each(run, run.order, layerPart));
  put(run.out, ref, layers === null ? catalog : withKey(catalog, "OCProperties", layers));
  return ref;
}

/** The /Info the result names: the file's own, or a new file's of what `about` says. */
function infoRef(run: Run, about: About | null): ObjRef | null {
  const info = run.own === null ? undefined : dictOf(run.own.src.doc.trailer)?.get("Info");
  const copy = run.built.get("own")?.copy;
  if (info !== undefined && copy !== undefined) return refOf(copy.value(info));
  const made = about === null ? null : infoOf(about);
  if (made === null) return null;
  const ref = run.numbers.next();
  put(run.out, ref, made);
  return ref;
}

/** The file's own encryption, which its trailer names with /ID; its dictionary is an object the result keeps as it is. */
function encryptOf(run: Run): PdfValue | null {
  const doc = run.own?.src.doc;
  const encrypt = doc?.sealed == null ? undefined : dictOf(doc.trailer)?.get("Encrypt");
  if (doc === undefined || encrypt === undefined) return null;
  const ref = refOf(encrypt);
  const dict = ref === null ? null : doc.get(ref);
  if (ref !== null && dict !== null) put(run.out, ref, dict);
  return encrypt;
}

/**
 * The whole file: the highest header of its parts, every object, its /Info, and the file's own /ID. The pages of an
 * encrypted file, and those brought into it, are stored under its key, so what it asks of a reader stays.
 */
function bytesOf(run: Run, catalog: ObjRef, about: About | null): Uint8Array {
  const info = infoRef(run, about);
  const encrypt = encryptOf(run);
  const sealed = run.own?.src.doc.sealed ?? null;
  const id = run.own === null ? undefined : dictOf(run.own.src.doc.trailer)?.get("ID");
  const version = Math.max(...[...run.parts.values()].map((p) => headerOf(p.src.doc)));
  const head = Uint8Array.from(`%PDF-${version.toFixed(1)}`, (c) => c.charCodeAt(0));
  const objects = [...run.out.values()].map((o) => (sealed === null ? o : { ...o, value: sealed(o) }));
  return wholeFile(head, objects, [
    ["Root", pdfRef(catalog)],
    ...(info === null ? [] : [["Info", pdfRef(info)] as const]),
    ...(encrypt === null ? [] : [["Encrypt", encrypt] as const]),
    ...(id === undefined ? [] : [["ID", id] as const]),
  ]);
}

function runOf(input: PagesInput): Run | PagesRefusal {
  const parts = new Map<Key, Part>();
  const slots = slotsOf(input, parts);
  if (!Array.isArray(slots)) return slots;
  const own = input.own === null ? null : (parts.get("own") ?? partOf("own", input.own));
  if (own !== null) parts.set("own", own);
  const numbers = numbersFrom(own === null ? 1 : own.src.doc.xref.size);
  for (const s of slots) {
    if (s.key !== "own") s.to = numbers.next();
    parts.get(s.key)?.pages.set(s.node.ref, s.to);
  }
  const whole =
    own !== null && slots.every((s) => s.key === "own") && slots.length === own.nodes.length;
  const same = whole && slots.every((s, i) => s.node.ref === own.nodes[i]?.ref);
  const out = new Map<number, Written>();
  const ctx = { numbers, out, taken: noNames() };
  const first = [...new Set(slots.map((s) => s.key))];
  const order = [...(own === null ? [] : ["own" as Key]), ...first.filter((k) => k !== "own")];
  const built = new Map<Key, Built>();
  for (const k of order) {
    const part = parts.get(k);
    if (part !== undefined) built.set(k, build(part, slots, ctx));
  }
  const tagged = whole && own !== null && hasTags(own.src.doc);
  return { own, parts, slots, built, first, order, same, tagged, numbers, out, names: ctx.taken.fields };
}

export function writePages(input: PagesInput): PagesWritten {
  const run = runOf(input);
  if (!("out" in run)) return { ok: false, refusal: run };
  const tree = run.numbers.next();
  const outline = writeTree(run, tree);
  const form = writeForm(run);
  const catalog = writeCatalog(run, { pages: tree, outline, form });
  const about = run.own === null ? (each(run, run.first.slice(0, 1), (p) => aboutOf(p.src.doc))[0] ?? null) : null;
  const bytes = bytesOf(run, catalog, about);
  const files = each(run, told(run), (part, b) => factsOf(part, b, run.same, run.names));
  const anyTags = [...run.parts.values()].some((p) => hasTags(p.src.doc));
  const tags = run.tagged ? "kept" : anyTags ? "dropped" : "none";
  return { ok: true, bytes, facts: { count: run.slots.length, files, tags, about } };
}
