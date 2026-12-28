// readPdf: the model of a file the object layer opened, read with PDFium's characters and page objects. Signatures
// come first, since revisions and the form name them; the form reader runs last, given the pages, and the lines
// its label finder used mark their blocks with the fields they label.
import type { EngineDoc, FontFact, PdfHiddenFact, SignatureModel } from "@agentic-office/contracts";
import type { AnchorId, ObjRef, PageKey } from "@agentic-office/types";
import { fileKind, type ObjectDoc } from "../objects/index.ts";
import { readSignatures } from "../sig/signatures.ts";
import { permissionsOf, rightsOf } from "../sig/rights.ts";
import { readAttachments } from "./attachments.ts";
import { bodySize, columnsIn, rawBlocks, tabled, type RawBlock } from "./blocks.ts";
import { terminalFields } from "./fields.ts";
import { fontFact } from "./fonts.ts";
import { formOwnOf } from "./form-own.ts";
import { layersOff, type ShownDoc } from "./layers-off.ts";
import { coveredSpans } from "./lines.ts";
import { readKept } from "./kept.ts";
import { pageLabels } from "./labels.ts";
import { headerOf, readMeta } from "./meta.ts";
import type {
  FormRead,
  PageModel,
  PdfAnchors,
  PdfFormReader,
  PdfModel,
  TextBlock,
  TextLine,
} from "./model.ts";
import { annotsOf, readNotes } from "./notes.ts";
import { countDestinations, readOutline } from "./outline.ts";
import { readPage, type PageRead } from "./page-read.ts";
import { placesOf } from "./places.ts";
import {
  contentStreams,
  displaySize,
  formXObjects,
  pageListing,
  sizeName,
  type PageNode,
} from "./pages.ts";
import { nameRepeats } from "./repeats.ts";
import { answeredPlaces, placedAnswers } from "../answer/read.ts";
import { earlierRead, keepReads, keptReads } from "./reuse.ts";
import { lentRead } from "./lent.ts";
import { revisionsOf } from "./revisions.ts";
import { readScripts } from "./scripts.ts";
import { readStructTree } from "./tagged.ts";
import { placeWidgets } from "./widgets.ts";

export interface PdfReadParts {
  readonly anchors: PdfAnchors;
  readonly form: PdfFormReader;
  /** The file this one was written from, whose page reads the pages it left alone take over (reuse.ts). */
  readonly earlier?: ObjectDoc | null;
  /** Another file read before, whose pages that draw the same lend their reads (lent.ts). */
  readonly beside?: ObjectDoc | null;
}

/** Each page's lines in its blocks' order, and its blocks with anchors and the fields their lines label. */
function textOf(
  page: PageRead,
  blocks: readonly RawBlock[],
  anchors: PdfAnchors,
  labelLines: ReadonlyMap<number, AnchorId[]>,
): { lines: TextLine[]; blocks: TextBlock[]; labelLines: PageModel["labelLines"] } {
  const ordered = [...new Set([...blocks.flatMap((b) => b.lines), ...page.lines])];
  const at = new Map(ordered.map((l, i) => [l, i]));
  const lines = ordered.map((l) => {
    const lead = l.text.length - l.text.trimStart().length;
    const [covered = [], cut = []] = [page.covered, page.cut].map((hidden) =>
      coveredSpans(l, hidden, page.chars).map((c) => ({ from: c.from - lead, to: c.to - lead })),
    );
    return {
      rect: l.rect,
      base: l.base,
      dir: l.dir,
      ...(l.aslant === true ? { aslant: true as const } : {}),
      invisible: l.invisible,
      spans: l.spans,
      text: l.text.trim(),
      covered,
      ...(cut.length === 0 ? {} : { cut }),
    };
  });
  const out = blocks.map((b, k): TextBlock => {
    const ix = b.lines.map((l) => at.get(l) ?? 0);
    const fields = [...new Set(ix.flatMap((i) => labelLines.get(i) ?? []))];
    return {
      anchor: anchors.anchorOf(
        { kind: "block", page: page.node.key, block: k },
        { words: b.text, before: blocks[k - 1]?.text ?? "" },
      ),
      kind: b.kind,
      rect: {
        x0: Math.min(...b.lines.map((l) => l.rect.x0)),
        top: Math.min(...b.lines.map((l) => l.rect.top)),
        x1: Math.max(...b.lines.map((l) => l.rect.x1)),
        bottom: Math.max(...b.lines.map((l) => l.rect.bottom)),
      },
      lines: ix,
      text: b.text,
      tag: b.tag,
      fields,
    };
  });
  const labelled = [...labelLines]
    .map(([line, fields]) => ({ line, fields: [...new Set(fields)] }))
    .sort((a, b) => a.line - b.line);
  return { lines, blocks: out, labelLines: labelled };
}

/** What names a page: its words, or for one with none what its drawing takes in the file. */
const pageWords = (page: PageRead, blocks: readonly { readonly text: string }[]): string =>
  page.stored === null
    ? blocks.map((b) => b.text).join("\n")
    : `${page.stored.bytes} ${page.stored.as}`;

function sharedForms(doc: ObjectDoc, nodes: readonly PageNode[]): Map<number, Set<PageKey>> {
  const users = new Map<ObjRef, number[]>();
  nodes.forEach((n, i) => {
    for (const x of formXObjects(doc, n.resources)) users.set(x, [...(users.get(x) ?? []), i]);
  });
  const out = new Map<number, Set<PageKey>>();
  for (const pages of users.values()) {
    if (pages.length < 2) continue;
    for (const i of pages) {
      const set = out.get(i) ?? new Set<PageKey>();
      for (const j of pages) {
        const key = nodes[j]?.key;
        if (j !== i && key !== undefined) set.add(key);
      }
      out.set(i, set);
    }
  }
  return out;
}

function fontsOf(doc: ObjectDoc, pages: readonly PageRead[]): Map<ObjRef, FontFact> {
  const out = new Map<ObjRef, FontFact>();
  for (const p of pages)
    for (const ref of p.fonts.keys()) {
      if (out.has(ref)) continue;
      const fact = fontFact(doc, ref);
      if (fact !== null) out.set(ref, fact);
    }
  return out;
}

function writableOf(
  doc: ObjectDoc,
  kind: PdfModel["kind"],
  signatures: readonly SignatureModel[],
): PdfModel["writable"] {
  if (kind !== "document") return { ok: false, why: kind };
  return doc.xref.repaired && signatures.length > 0
    ? { ok: false, why: "repaired_signed" }
    : { ok: true };
}

const labelMap = (form: FormRead | null, page: number): Map<number, AnchorId[]> => {
  const out = new Map<number, AnchorId[]>();
  for (const l of form?.labelLines ?? [])
    if (l.page === page) out.set(l.line, [...(out.get(l.line) ?? []), l.field]);
  return out;
};

/** The engine, with each page's characters and objects served from its read: the form's labels read them again. */
function servedFrom(engine: EngineDoc, reads: readonly PageRead[]): EngineDoc {
  return {
    pageCount: engine.pageCount,
    chars: (i) => {
      const r = reads[i];
      return r === undefined ? engine.chars(i) : Promise.resolve(r.chars);
    },
    objects: (i) => {
      const r = reads[i];
      return r === undefined ? engine.objects(i) : Promise.resolve(r.objects);
    },
    formFields: () => engine.formFields(),
    annots: (i) => engine.annots(i),
    render: (i, o) => engine.render(i, o),
    close: () => engine.close(),
  };
}

export async function readPdf(
  opened: { readonly doc: ObjectDoc; readonly engine: ShownDoc },
  parts: PdfReadParts,
): Promise<PdfModel> {
  const { doc, engine } = opened;
  const { anchors } = parts;
  const { nodes, at: placeOf, again } = pageListing(doc);
  const fields = terminalFields(doc);
  const signatures = readSignatures(doc, fields);
  const tree = readStructTree(doc);
  const reads: PageRead[] = [];
  const [own, lent] = [earlierRead(doc, parts.earlier ?? null), lentRead(doc, parts.beside ?? null)];
  // Read for itself, a page of a file that is held open is read once.
  const before = engine.apart === true ? keptReads(doc) : undefined;
  const left = (i: number): boolean => engine.leaves?.(i) === true;
  const blank: ShownDoc = { ...engine, chars: () => Promise.resolve([]), objects: () => Promise.resolve([]) };
  const earlier = nodes.map((node, i) => (left(i) ? null : (before?.[i] ?? own(node, i) ?? (i < engine.pageCount ? lent(node, i) : null))));
  engine.ahead?.(earlier.flatMap((r, i) => (r === null && i < engine.pageCount && !left(i) ? [i] : [])));
  for (const [i, node] of nodes.entries())
    reads.push(earlier[i] ?? (await readPage(doc, left(i) ? blank : engine, node, i)));
  keepReads(doc, reads, left);
  const told = (engine.apart === true ? reads.map((r) => [r]) : [reads]).flatMap((together) => {
    const known = columnsIn(together.map((r) => r.seen));
    const found = together.map((r) =>
      tabled({ lines: r.seen, objects: r.objects, ref: r.node.ref, height: displaySize(r.node).h }, tree, known),
    );
    const body = bodySize(found);
    return nameRepeats(found.map((p) => rawBlocks(p, tree, { body, known }))).map((blocks) => ({ blocks, body }));
  });
  const named = told.map((t) => t.blocks);
  const annots = annotsOf(doc, nodes);
  const notes = readNotes({ doc, pages: nodes, chars: reads.map((r) => r.chars), anchors }, annots);
  const widgets = placeWidgets(doc, nodes, fields, annots, anchors);
  const labels = pageLabels(doc, nodes.length + again.length);
  const shared = sharedForms(doc, nodes);
  const pageModel = (r: PageRead, i: number, form: FormRead | null): PageModel => ({
    anchor: anchors.anchorOf(
      { kind: "page", page: r.node.key },
      { words: pageWords(r, named[i] ?? []), before: "" },
    ),
    key: r.node.key,
    ref: r.node.ref,
    label: labels[placeOf[i] ?? i] ?? null,
    boxes: r.node.boxes,
    inherited: r.node.inherited,
    rotate: r.node.rotate,
    userUnit: r.node.userUnit,
    size: sizeName(r.node),
    text: r.text,
    blank: r.blank,
    unseen: r.unseen,
    pastEdge: r.pastEdge,
    marks: r.marks,
    stored: r.stored,
    ...textOf(r, named[i] ?? [], anchors, labelMap(form, i)),
    images: r.images,
    // Given with their anchors once every other anchor is drawn, below.
    darkBoxes: [],
    rules: r.rules,
    fills: r.fills,
    strokes: r.strokes,
    // Given with their anchors after the boxes', below.
    places: [],
    stamps: r.stamps,
    // Given their places with the places, below.
    answers: r.answers,
    widgets: widgets.byPage[i] ?? [],
    // The form area is keyed one past the page's last block, so its anchor is kept as a block's is.
    formArea:
      (widgets.byPage[i] ?? []).length === 0
        ? null
        : anchors.anchorOf(
            { kind: "block", page: r.node.key, block: (named[i] ?? []).length },
            { words: "form", before: `page ${i + 1}` },
          ),
    notes: notes.filter((n) => n.page === r.node.key).map((n) => n.anchor),
    content: { streams: contentStreams(doc, r.node), sharedWith: [...(shared.get(i) ?? [])] },
  });
  const first = reads.map((r, i) => pageModel(r, i, null));
  const form = await parts.form({
    doc,
    engine: servedFrom(engine, reads),
    pages: first,
    fields,
    signatures,
    anchors,
  });
  const scripts = readScripts(doc, nodes, fields, annots);
  // The boxes' anchors are asked after every other key, so that the anchors a file's other parts drew before boxes had
  // any stay as they were.
  const boxed = (form === null ? first : reads.map((r, i) => pageModel(r, i, form))).map(
    (p, i) => ({
      ...p,
      darkBoxes: (reads[i]?.boxes ?? []).map(({ rect, picture }, box) => ({
        anchor: anchors.anchorOf(
          { kind: "box", page: p.key, box },
          { words: "", before: `page ${i + 1}` },
        ),
        rect,
        picture,
      })),
    }),
  );
  // A file with no form fields has its printed places for answers read, their anchors asked after the boxes'. A form
  // with fields has only the places that hold answers ao wrote into its pages, so each answer reads back whatever
  // fields the form has gained.
  const pages = boxed.map((p, i) => {
    if (fields.length > 0 && p.answers.length === 0) return p;
    const found = answeredPlaces(
      placesOf(reads[i]?.strokes ?? [], reads[i]?.seen ?? [], told[i]?.body ?? 0),
      p.answers,
      { body: told[i]?.body ?? 0, all: fields.length === 0 },
    );
    const places = found.map((place, k) => ({
      ...place,
      anchor: anchors.anchorOf(
        { kind: "place", page: p.key, place: k },
        { words: place.label, before: `page ${i + 1}` },
      ),
    }));
    return { ...p, places, answers: placedAnswers(p.answers, places) };
  });
  const revisions = revisionsOf(doc, signatures);
  const hidden: PdfHiddenFact[] = [
    ...widgets.hidden,
    ...reads.flatMap((r) => r.hidden),
    ...notes.filter((n) => n.hidden).map((n) => ({ fact: "hidden_note" as const, note: n.anchor })),
    ...scripts.hidden,
    ...layersOff(doc, reads.map((r) => r.offLayers)),
    ...(revisions.length > 1
      ? [{ fact: "earlier_revisions" as const, count: revisions.length - 1 }]
      : []),
  ];
  const kind = fileKind(doc);
  return {
    header: headerOf(doc),
    bytes: doc.bytes.length,
    revisions,
    xref: { last: doc.xref.last, repaired: doc.xref.repaired, linearized: doc.xref.linearized },
    kind,
    encryption: doc.encryption,
    writable: writableOf(doc, kind, signatures),
    pages,
    listedAgain: again.map((i) => i + 1),
    fonts: fontsOf(doc, reads),
    form: form?.form ?? null,
    formOwn: await formOwnOf(doc, parts.earlier ?? null),
    notes,
    signatures,
    rights: rightsOf({ signatures, form: form?.form ?? null, permissions: permissionsOf(doc) }),
    outline: readOutline(doc, nodes),
    destinations: countDestinations(doc),
    attachments: readAttachments(doc, annots, notes),
    tags: tree?.facts ?? null,
    meta: readMeta(doc),
    scripts: scripts.scripts,
    hidden,
    kept: readKept(doc, nodes, annots),
  };
}
