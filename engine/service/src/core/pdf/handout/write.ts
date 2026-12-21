// A handout written: each slide page of a drawn deck set on a sheet as a form (its own drawing, vector, never a
// picture) where layout.ts places it, a thin outline round it, its number small at its top left, and the ruled lines
// for notes. The object layer's values and its whole-file writer: the slide pages' objects are copied once, each
// page's drawing becomes one form, and the sheets are new pages under a new page tree, with the slides' links on them
// (links.ts).
import { zlibSync } from "fflate";
import type { ObjRef } from "@agentic-office/types";
import {
  dictOf,
  pdfArray,
  pdfDict,
  pdfLatin1,
  pdfName,
  pdfNum,
  pdfRef,
  pdfStream,
  refOf,
  refParts,
  wholeFile,
  type ObjectDoc,
  type PdfValue,
} from "../objects/index.ts";
import { at, catalogOf, pageTree, resolve, type PageNode } from "../read/index.ts";
import { copier, numbersFrom, type Copier, type Numbers, type Written } from "../pages/copy.ts";
import { treeNodes } from "../pages/page.ts";
import { handoutLayout, type HandoutAsk, type HandoutLayout, type Placed } from "./layout.ts";
import { linksOn, type OnSheet } from "./links.ts";

export interface Handout {
  readonly bytes: Uint8Array;
  readonly layout: HandoutLayout;
}

const n2 = (n: number): string => (Math.round(n * 100) / 100).toString();
/** A scale: a hundredth would leave a slide a thousand points wide up to 5 short of its outline. */
const n6 = (n: number): string => (Math.round(n * 1e6) / 1e6).toString();
const latin1 = (text: string): Uint8Array => Uint8Array.from(text, (c) => c.charCodeAt(0) & 0xff);

/** A page's drawing as one stream: its content streams decoded and joined; null when one will not decode. */
function drawingOf(doc: ObjectDoc, node: PageNode): Uint8Array | null {
  const given = node.dict.get("Contents") ?? null;
  const list = resolve(doc, given);
  const refs = list?.t === "array" ? list.v.map((v) => refOf(v)) : [refOf(given)];
  const parts: Uint8Array[] = [];
  for (const ref of refs) {
    if (ref === null) continue;
    const data = doc.decoded(ref);
    if (!(data instanceof Uint8Array)) return null;
    parts.push(data, latin1("\n"));
  }
  const out = new Uint8Array(parts.reduce((n, p) => n + p.length, 0));
  let o = 0;
  for (const p of parts) {
    out.set(p, o);
    o += p.length;
  }
  return out;
}

const put = (out: Map<number, Written>, ref: ObjRef, value: PdfValue): void => {
  const { num, gen } = refParts(ref);
  out.set(num, { num, gen, value });
};

function onSheet(p: Placed, boxes: readonly PageNode[]): OnSheet {
  const crop = boxes[p.slide]?.boxes.crop ?? [0, 0, 1, 1];
  const sx = p.box.w / (crop[2] - crop[0]);
  const sy = p.box.h / (crop[3] - crop[1]);
  return { sx, sy, tx: p.box.x - sx * crop[0], ty: p.box.y - sy * crop[1] };
}

/** The operators of one sheet: each slide's form at its box, its outline, its number, its lines. */
function sheetOps(placed: readonly Placed[], numbers: readonly number[], boxes: readonly PageNode[]): string {
  const ops: string[] = [];
  for (const p of placed) {
    const { sx, sy, tx, ty } = onSheet(p, boxes);
    ops.push(`q ${n6(sx)} 0 0 ${n6(sy)} ${n2(tx)} ${n2(ty)} cm /S${p.slide + 1} Do Q`);
    ops.push(`q 0.5 w 0.6 G ${n2(p.box.x)} ${n2(p.box.y)} ${n2(p.box.w)} ${n2(p.box.h)} re S Q`);
    const label = String(numbers[p.slide] ?? p.slide + 1);
    // Helvetica's digits are 0.556 em wide: the number ends 5 pt left of the slide, its top at the slide's.
    const x = p.box.x - 5 - label.length * 0.556 * 8;
    ops.push(`BT /F1 8 Tf 0.35 g ${n2(x)} ${n2(p.box.y + p.box.h - 6)} Td (${label}) Tj ET`);
    if (p.rules.length > 0) {
      const lines = p.rules.map((r) => `${n2(r.x0)} ${n2(r.y)} m ${n2(r.x1)} ${n2(r.y)} l`);
      ops.push(`q 0.5 w 0.55 G ${lines.join(" ")} S Q`);
    }
  }
  return ops.join("\n");
}

/** Copies the objects the slide pages reach into `out`, no page of theirs among them. */
function slideCopier(
  doc: ObjectDoc,
  nodes: readonly PageNode[],
  numbers: Numbers,
  out: Map<number, Written>,
): Copier {
  const pagesRoot = dictOf(catalogOf(doc))?.get("Pages") ?? null;
  const cut = new Set([...treeNodes(doc, pagesRoot)]);
  const pages = new Map<ObjRef, ObjRef | null>(nodes.map((n) => [n.ref, null]));
  return copier({ doc, own: false, pages, cut, instead: () => null, entries: (d) => d }, numbers, out);
}

/** Each slide page as a form: its drawing, crop box, resources and group, the objects they reach copied. */
function formsOf(
  doc: ObjectDoc,
  nodes: readonly PageNode[],
  copy: Copier,
  numbers: Numbers,
  out: Map<number, Written>,
): ObjRef[] | null {
  const forms: ObjRef[] = [];
  for (const node of nodes) {
    const drawing = drawingOf(doc, node);
    if (drawing === null) return null;
    const group = node.dict.get("Group");
    const ref = numbers.next();
    put(
      out,
      ref,
      pdfStream(
        [
          ["Type", pdfName("XObject")],
          ["Subtype", pdfName("Form")],
          ["BBox", pdfArray(node.boxes.crop.map(pdfNum))],
          ["Resources", copy.value(node.resources ?? pdfDict([]))],
          ...(group === undefined ? [] : [["Group", copy.value(group)] as const]),
          ["Filter", pdfName("FlateDecode")],
        ],
        zlibSync(drawing),
      ),
    );
    forms.push(ref);
  }
  return forms;
}

/**
 * The slide pages of `slides` (a PDF, one slide a page) as a handout. `numbers`: each page's slide number.
 * Null when a page's drawing does not decode.
 */
export function writeHandout(
  slides: ObjectDoc,
  numbers: readonly number[],
  ask: HandoutAsk,
): Handout | null {
  const nodes = pageTree(slides);
  const first = nodes[0];
  if (first === undefined) return null;
  const crop = first.boxes.crop;
  const layout = handoutLayout(nodes.length, [crop[2] - crop[0], crop[3] - crop[1]], ask);
  const out = new Map<number, Written>();
  const refs = numbersFrom(1);
  const copy = slideCopier(slides, nodes, refs, out);
  const forms = formsOf(slides, nodes, copy, refs, out);
  if (forms === null) return null;
  const tree = refs.next();
  const font = refs.next();
  put(out, font, pdfDict([
    ["Type", pdfName("Font")],
    ["Subtype", pdfName("Type1")],
    ["BaseFont", pdfName("Helvetica")],
    ["Encoding", pdfName("WinAnsiEncoding")],
  ]));
  const sheets = layout.sheets.map((placed) => ({ page: refs.next(), placed }));
  /** Where each slide page stands: its sheet, scrolled to its top left at the zoom the reader has. */
  const places = new Map(
    sheets.flatMap(({ page, placed }) =>
      placed.map((p): readonly [ObjRef | undefined, PdfValue] => [
        nodes[p.slide]?.ref,
        pdfArray([pdfRef(page), pdfName("XYZ"), pdfNum(p.box.x), pdfNum(p.box.y + p.box.h), pdfNum(0)]),
      ]),
    ),
  );
  const kids = sheets.map(({ page, placed }) => {
    const content = refs.next();
    const links = placed.flatMap((p) => {
      const node = nodes[p.slide];
      return node === undefined ? [] : linksOn(slides, node, onSheet(p, nodes), (to) => places.get(to) ?? null, copy);
    });
    const ops = sheetOps(placed, numbers, nodes);
    put(out, content, pdfStream([["Filter", pdfName("FlateDecode")]], zlibSync(latin1(ops))));
    const xobjects = placed.map((p) => [`S${p.slide + 1}`, pdfRef(forms[p.slide] ?? tree)] as const);
    put(out, page, pdfDict([
      ["Type", pdfName("Page")],
      ["Parent", pdfRef(tree)],
      ["MediaBox", pdfArray([0, 0, ...layout.size].map(pdfNum))],
      ["Resources", pdfDict([["XObject", pdfDict(xobjects)], ["Font", pdfDict([["F1", pdfRef(font)]])]])],
      ["Contents", pdfRef(content)],
      ...(links.length === 0 ? [] : [["Annots", pdfArray(links)] as const]),
    ]));
    return pdfRef(page);
  });
  const count = pdfNum(kids.length);
  put(out, tree, pdfDict([["Type", pdfName("Pages")], ["Kids", pdfArray(kids)], ["Count", count]]));
  const lang = at(slides, catalogOf(slides), "Lang");
  const catalog = refs.next();
  put(out, catalog, pdfDict([
    ["Type", pdfName("Catalog")],
    ["Pages", pdfRef(tree)],
    ...(lang === null ? [] : [["Lang", lang] as const]),
  ]));
  const info = infoOf(slides);
  const infoRef = refs.next();
  put(out, infoRef, info);
  const head = latin1("%PDF-1.7");
  const bytes = wholeFile(head, [...out.values()], [["Root", pdfRef(catalog)], ["Info", pdfRef(infoRef)]]);
  return { bytes, layout };
}

/** The drawing's title and producer, with ao named as what placed its pages. */
function infoOf(doc: ObjectDoc): PdfValue {
  const info = dictOf(resolve(doc, dictOf(doc.trailer)?.get("Info")));
  const plain = (key: string): PdfValue | null => {
    const v = resolve(doc, info?.get(key));
    return v?.t === "str" ? v : null;
  };
  const title = plain("Title");
  const producer = plain("Producer");
  return pdfDict([
    ...(title === null ? [] : [["Title", title] as const]),
    ["Creator", pdfLatin1("ao, a handout of the drawn slides")],
    ...(producer === null ? [] : [["Producer", producer] as const]),
  ]);
}

