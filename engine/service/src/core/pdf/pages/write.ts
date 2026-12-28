// A page list written as a whole new file: each listed page from the file itself or from an attached file, in order,
// turned on top of its own turn, under one new page tree, with the notes, form fields, links and bookmarks of its
// pages, and every source's facts for the receipt. No renderer and no other tool: the object layer's values and its
// whole-file writer. The file itself keeps its catalog and object numbers; a new file has neither.
import type { PagesFacts, PagesFileFacts } from "@agentic-office/contracts";
import type { ObjRef } from "@agentic-office/types";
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
  type FormOwn,
  type ObjectDoc,
  type PdfDict,
  type PdfValue,
} from "../objects/index.ts";
import { at, catalogOf, pageListing, resolve } from "../read/index.ts";
import { pageLabels } from "../read/labels.ts";
import { headerOf } from "../read/meta.ts";
import { aboutOf, infoOf, type About } from "./about.ts";
import { catalogLeft, formOf, langOf, newCatalog, ownCatalog } from "./catalog.ts";
import { copier, numbersFrom, type Copier, type Numbers, type Written } from "./copy.ts";
import { layerFacts, layersOf, type LayerPart } from "./layers.ts";
import { formOfResult } from "./form-own.ts";
import { entriesNow, scriptNow, scriptsOn } from "./names.ts";
import { fieldTree, hasXfa, inTree, keptFields, type FormsSoFar, type KeptFields } from "./fields.ts";
import { noLooks } from "./form-look.ts";
import { noNames } from "./result-names.ts";
import { bookmarksOf, titledItem, writeBookmarks, type Bookmarks } from "./outline.ts";
import { annotsOf, keptAnnots, linkInstead, pageDict, treeNodes, type PageCount } from "./page.ts";
import { partOf, placePages, slotsOf, type Key, type PagesInput, type PagesRefusal, type Part, type Slot } from "./slots.ts";

export type PagesWritten =
  | {
      readonly ok: true;
      readonly bytes: Uint8Array;
      readonly facts: PagesFacts;
      /** What the sources' forms themselves set the result's boxes, to write it with (notes/history.ts fitsKept). */
      readonly form: FormOwn;
    }
  | { readonly ok: false; readonly refusal: PagesRefusal };

interface Built {
  readonly copy: Copier;
  readonly kept: KeptFields;
  readonly dropped: ReadonlySet<ObjRef>;
  readonly signed: PagesFileFacts["signatures"];
  readonly unread: PagesFileFacts["unread"];
  readonly count: PageCount;
  marks: Bookmarks | null;
}

const put = (out: Map<number, Written>, ref: ObjRef, value: PdfValue): void => {
  const { num, gen } = refParts(ref);
  out.set(num, { num, gen, value });
};
const rootRef = (doc: ObjectDoc): ObjRef | null => refOf(dictOf(doc.trailer)?.get("Root") ?? null);
const hasTags = (doc: ObjectDoc): boolean => at(doc, catalogOf(doc), "StructTreeRoot") !== null;
/** The version a file says it is, in its header or later in its catalog. */
const versionOf = (doc: ObjectDoc): number => Number(headerOf(doc).slice("%PDF-".length));

/** A part's fields, signatures and copier, its fields renamed where `taken` has their names. */
function build(
  part: Part,
  slots: readonly Slot[],
  ctx: { readonly numbers: Numbers; readonly out: Map<number, Written> } & Omit<FormsSoFar, "file">,
): Built {
  const doc = part.src.doc;
  const tree = fieldTree(doc);
  const onPages = new Set(
    slots
      .filter((s) => s.key === part.key)
      .flatMap((s) => annotsOf(doc, s.node).flatMap((a) => refOf(a) ?? [])),
  );
  const anywhere = tree.signed.length === 0 ? onPages : new Set(part.nodes.flatMap((node) => annotsOf(doc, node).flatMap((a) => refOf(a) ?? [])));
  const widgets = new Set([...onPages].filter((w) => inTree(tree, w)));
  const kept = keptFields(doc, tree, widgets, { ...ctx, file: part.key === "own" ? null : part.src.name });
  const root = rootRef(doc);
  const pagesRoot = dictOf(catalogOf(doc))?.get("Pages") ?? null;
  const cut = new Set([...treeNodes(doc, pagesRoot), ...kept.cut, ...(root === null ? [] : [root])]);
  const instead = (r: ObjRef): PdfValue | null => kept.instead(r) ?? linkInstead(doc, pdfRef(r));
  const entries = (d: PdfDict): PdfDict => entriesNow(doc, d, kept.renames);
  const own = part.key === "own";
  const copy = copier({ doc, own, pages: part.reach, cut, instead, entries }, ctx.numbers, ctx.out);
  const signed = tree.signed
    // One whose field stands on no page at all goes as well.
    .filter((f) => f.widgets.some((w) => onPages.has(w)) || !f.widgets.some((w) => anywhere.has(w)))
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
  /** The file's tags stay: the result holds every page of the file and no other but new blank ones. */
  readonly tagged: boolean;
  readonly numbers: Numbers;
  readonly out: Map<number, Written>;
  /** The full names of the result's fields, each with the file it is of, null for the one written into. */
  readonly names: ReadonlyMap<string, string | null>;
}

/**
 * The labels a viewer gave a part's first and last page in the result, which holds none: null where the result is the
 * file as it was, or where each is the page's number in the result, as a viewer numbers pages with no labels.
 */
function labelsLost(run: Run, part: Part): PagesFileFacts["labels"] {
  if (part.key === "own" && run.same) return null;
  const { at, again } = pageListing(part.src.doc);
  const all = pageLabels(part.src.doc, part.nodes.length + again.length);
  const here = run.slots.flatMap((s, i) =>
    s.key === part.key ? [{ label: all[at[part.nodes.indexOf(s.node)] ?? 0] ?? null, number: String(i + 1) }] : [],
  );
  const [first, last] = [here[0]?.label ?? null, here.at(-1)?.label ?? null];
  if (first === null || last === null || here.every((p) => p.label === p.number)) return null;
  return { first, last };
}

/** The part's pages in the result that its file lists again, from 1. */
function againOf(run: Run, part: Part): number[] {
  const again = new Set(pageListing(part.src.doc).again);
  const here = run.slots.flatMap((s) => (s.key === part.key ? [part.nodes.indexOf(s.node)] : []));
  return here.filter((i) => again.has(i)).map((i) => i + 1);
}

function factsOf(run: Run, part: Part, b: Built): PagesFileFacts {
  const { same, names } = run;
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
      // Without one of the fields it reads it is no longer computed, whatever the others are.
      const gone = of.filter((n) => !names.has(n.now));
      if (gone.length > 0) return [{ field, of: gone.map((n) => n.was), now: null }];
      return [...new Set(of.map((n) => names.get(n.now)))].map((file) => ({
        field,
        of: of.filter((n) => names.get(n.now) === file).map((n) => n.was),
        now: file === undefined ? null : { file },
      }));
    }),
    signatures: b.signed,
    droppedBookmarks: b.marks?.dropped ?? [],
    actingBookmarks: b.marks?.acting ?? [],
    labels: labelsLost(run, part),
    listedAgain: againOf(run, part),
    droppedLinks: b.count.droppedLinks,
    scripts: left.scripts,
    attachments: left.attachments,
    secondLayer: hasXfa(part.src.doc) && !(own && same),
    layers: layerFacts(layerPart(part, b)),
  };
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
      const plan = { doc: part.src.doc, pages: part.reach, dropped: b.dropped };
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
  const items = each(run, run.first, (part, b) => {
    const own = b.marks?.items ?? [];
    const first = run.slots.find((s) => s.key === part.key);
    // A page listed twice is of a part of its own.
    return part.src.bookmark === undefined || first === undefined || part.key.includes("\u0000") ? own : [titledItem(part.src.bookmark, first.to, own)];
  }).flat();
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
 * The whole file: the highest version of its parts, every object, its /Info, and the file's own /ID. The pages of an
 * encrypted file, and those brought into it, are stored under its key, so what it asks of a reader stays.
 */
function bytesOf(run: Run, catalog: ObjRef, about: About | null): Uint8Array {
  const info = infoRef(run, about);
  const encrypt = encryptOf(run);
  const sealed = run.own?.src.doc.sealed ?? null;
  const id = run.own === null ? undefined : dictOf(run.own.src.doc.trailer)?.get("ID");
  const version = Math.max(...[...run.parts.values()].map((p) => versionOf(p.src.doc)));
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
  }
  placePages(slots, parts);
  const taken = slots.filter((s) => parts.get(s.key)?.src.blank !== true);
  const whole = own !== null && taken.every((s) => s.key === "own") && taken.length === own.nodes.length;
  const same = whole && slots.length === taken.length && slots.every((s, i) => s.node.ref === own.nodes[i]?.ref);
  const out = new Map<number, Written>();
  const ctx = { numbers, out, taken: noNames(), looks: noLooks() };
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
  const about = run.own === null ? (input.about ?? each(run, run.first.slice(0, 1), (p) => aboutOf(p.src.doc))[0] ?? null) : null;
  const bytes = bytesOf(run, catalog, about);
  const files = each(run, told(run), (part, b) => (part.src.blank === true ? [] : [factsOf(run, part, b)])).flat();
  const anyTags = [...run.parts.values()].some((p) => hasTags(p.src.doc));
  const tags = run.tagged ? "kept" : anyTags ? "dropped" : "none";
  const own = formOfResult(each(run, run.order, (part, b) => ({ form: part.src.form, copy: b.copy })));
  return { ok: true, bytes, facts: { count: run.slots.length, files, tags, about }, form: own };
}
