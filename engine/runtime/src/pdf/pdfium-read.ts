// What PDFium reads of an open page, run inside its worker: characters with their boxes, fonts, sizes and render
// modes; page objects; annotations; and the form layer's fields. Boxes leave in display space: points, the crop box
// with /Rotate applied, origin at the top left.
import type { WrappedPdfiumModule } from "@embedpdf/pdfium";
import type { Rect } from "@agentic-office/types";
import type { AnnotsAnswer, CharsAnswer, FieldsAnswer, ObjectsAnswer } from "./pdfium-jobs.ts";
import { outlineOf } from "./pdfium-path.ts";

/** One open document in the worker: the bytes PDFium reads from stay allocated until it closes. */
export interface OpenDoc {
  readonly doc: number;
  readonly data: number;
  readonly info: number;
  readonly form: number;
  readonly pageCount: number;
}

// FPDF_PageToDevice answers whole device units; a hundred per point keeps a hundredth of a point.
const UNITS = 100;

export interface DisplayMap {
  rect(left: number, bottom: number, right: number, top: number): Rect;
  point(x: number, y: number): [number, number];
  free(): void;
}

/** Maps user space to display space for one loaded page. */
export function displayMap(l: WrappedPdfiumModule, page: number): DisplayMap {
  const w = Math.round(l.FPDF_GetPageWidthF(page) * UNITS);
  const h = Math.round(l.FPDF_GetPageHeightF(page) * UNITS);
  const out = l.pdfium.wasmExports.malloc(8);
  const point = (x: number, y: number): [number, number] => {
    l.FPDF_PageToDevice(page, 0, 0, w, h, 0, x, y, out, out + 4);
    return [l.pdfium.getValue(out, "i32") / UNITS, l.pdfium.getValue(out + 4, "i32") / UNITS];
  };
  return {
    rect(left: number, bottom: number, right: number, top: number): Rect {
      const [ax, ay] = point(left, bottom);
      const [bx, by] = point(right, top);
      return {
        x0: Math.min(ax, bx),
        top: Math.min(ay, by),
        x1: Math.max(ax, bx),
        bottom: Math.max(ay, by),
      };
    },
    point,
    free: (): void => l.pdfium.wasmExports.free(out),
  };
}

/** Runs `use` on a loaded page and closes it. */
export function withPage<T>(
  l: WrappedPdfiumModule,
  d: OpenDoc,
  index: number,
  use: (page: number) => T,
): T {
  const page = l.FPDF_LoadPage(d.doc, index);
  if (page === 0) throw new Error(`PDFium could not load page ${index + 1}`);
  try {
    return use(page);
  } finally {
    l.FPDF_ClosePage(page);
  }
}

function utf8(l: WrappedPdfiumModule, read: (buffer: number, size: number) => number): string {
  const size = 512;
  const buffer = l.pdfium.wasmExports.malloc(size);
  try {
    return read(buffer, size) > 0 ? l.pdfium.UTF8ToString(buffer) : "";
  } finally {
    l.pdfium.wasmExports.free(buffer);
  }
}

/** A UTF-16LE string PDFium writes after it says how many bytes it needs. */
function utf16(l: WrappedPdfiumModule, read: (buffer: number, size: number) => number): string {
  const size = read(0, 0);
  if (size <= 2) return "";
  const buffer = l.pdfium.wasmExports.malloc(size);
  try {
    read(buffer, size);
    return l.pdfium.UTF16ToString(buffer);
  } finally {
    l.pdfium.wasmExports.free(buffer);
  }
}

interface ObjectInfo {
  readonly index: number;
  readonly mcid: number;
  readonly artifact: boolean;
}

function marked(l: WrappedPdfiumModule, obj: number, name: string): boolean {
  for (let i = 0; i < l.FPDFPageObj_CountMarks(obj); i++) {
    const mark = l.FPDFPageObj_GetMark(obj, i);
    if (mark === 0) continue;
    const got = utf16(l, (b, n) => {
      const size = l.pdfium.wasmExports.malloc(4);
      try {
        l.FPDFPageObjMark_GetName(mark, b, n, size);
        return l.pdfium.getValue(size, "i32") as number;
      } finally {
        l.pdfium.wasmExports.free(size);
      }
    });
    if (got === name) return true;
  }
  return false;
}

/**
 * Each page object's handle, those inside form XObjects included, with the page-order index of the top-level object
 * that draws it, its marked-content id (the drawing form's when it has none) and whether an Artifact mark holds it.
 */
function objectIndex(l: WrappedPdfiumModule, page: number): Map<number, ObjectInfo> {
  const out = new Map<number, ObjectInfo>();
  const visit = (obj: number, outer: ObjectInfo | null, index: number, depth: number): void => {
    const own = l.FPDFPageObj_GetMarkedContentID(obj);
    const info = {
      index: outer?.index ?? index,
      mcid: own >= 0 ? own : (outer?.mcid ?? -1),
      artifact: (outer?.artifact ?? false) || marked(l, obj, "Artifact"),
    };
    out.set(obj, info);
    if (l.FPDFPageObj_GetType(obj) !== 5 || depth > 8) return;
    for (let k = 0; k < l.FPDFFormObj_CountObjects(obj); k++)
      visit(l.FPDFFormObj_GetObject(obj, k), info, index, depth + 1);
  };
  for (let i = 0; i < l.FPDFPage_CountObjects(page); i++)
    visit(l.FPDFPage_GetObject(page, i), null, i, 0);
  return out;
}

const hex = (n: number): string => n.toString(16).padStart(2, "0");

/** "#rrggbb" and the alpha from a getter of four unsigned ints into `c`, 16 bytes; null when PDFium has none. */
function colorOf(
  l: WrappedPdfiumModule,
  c: number,
  get: (r: number, g: number, b: number, a: number) => boolean,
): { readonly rgb: string; readonly alpha: number } | null {
  if (!get(c, c + 4, c + 8, c + 12)) return null;
  const [r, g, b, a] = [0, 4, 8, 12].map((k) => (l.pdfium.getValue(c + k, "i32") as number) & 255);
  return { rgb: `#${hex(r ?? 0)}${hex(g ?? 0)}${hex(b ?? 0)}`, alpha: a ?? 255 };
}

// The size a character is drawn at: FPDFText_GetFontSize is the /Tf operand alone, 1 in files that scale text by
// the matrix, so the matrix's scale (the root of its determinant) multiplies it. `m` holds 24 bytes.
function drawnSize(l: WrappedPdfiumModule, text: number, i: number, m: number): number {
  const size = l.FPDFText_GetFontSize(text, i);
  if (!l.FPDFText_GetMatrix(text, i, m)) return size;
  const [a, b, c, d] = [0, 4, 8, 12].map((k) => l.pdfium.getValue(m + k, "float") as number);
  const scale = Math.sqrt(Math.abs((a ?? 0) * (d ?? 0) - (b ?? 0) * (c ?? 0)));
  return scale > 0 ? size * scale : size;
}

type Placed = Pick<CharsAnswer[number], "rect" | "origin">;

/** Character `i` of text page `t`: its box and origin on the display `m`; `at` holds 48 bytes. */
function placed(l: WrappedPdfiumModule, t: number, i: number, at: number, m: DisplayMap): Placed {
  l.FPDFText_GetCharBox(t, i, at, at + 8, at + 16, at + 24);
  const has = l.FPDFText_GetCharOrigin(t, i, at + 32, at + 40);
  const [left = 0, right = 0, bottom = 0, top = 0, x = 0, y = 0] = [0, 8, 16, 24, 32, 40].map(
    (k) => l.pdfium.getValue(at + k, "double") as number,
  );
  const [ox, oy] = has ? m.point(x, y) : m.point(left, bottom);
  return { rect: m.rect(left, bottom, right, top), origin: { x: ox, y: oy } };
}

export function chars(l: WrappedPdfiumModule, page: number): CharsAnswer {
  const text = l.FPDFText_LoadPage(page);
  const map = displayMap(l, page);
  const box = l.pdfium.wasmExports.malloc(48);
  try {
    const objects = objectIndex(l, page);
    const out = [];
    for (let i = 0; i < l.FPDFText_CountChars(text); i++) {
      const { rect, origin } = placed(l, text, i, box, map);
      const obj = l.FPDFText_GetTextObject(text, i);
      const info = obj === 0 ? undefined : objects.get(obj);
      const fill = colorOf(l, box + 32, (r, g, b, a) =>
        l.FPDFText_GetFillColor(text, i, r, g, b, a),
      );
      out.push({
        ch: String.fromCodePoint(l.FPDFText_GetUnicode(text, i)),
        rect,
        font: utf8(l, (b, n) => l.FPDFText_GetFontInfo(text, i, b, n, 0)),
        size: drawnSize(l, text, i, box),
        mode: obj === 0 ? -1 : l.FPDFTextObj_GetTextRenderMode(obj),
        obj: info?.index ?? -1,
        color: fill?.rgb ?? "#000000",
        alpha: fill?.alpha ?? 255,
        weight: l.FPDFText_GetFontWeight(text, i),
        angle: Math.round((l.FPDFText_GetCharAngle(text, i) * 180) / Math.PI),
        origin,
        mcid: info?.mcid ?? -1,
        artifact: info?.artifact ?? false,
      });
    }
    return out;
  } finally {
    l.pdfium.wasmExports.free(box);
    map.free();
    l.FPDFText_ClosePage(text);
  }
}

/** A path's fill and stroke as it draws them: FPDFPath_GetDrawMode's fill mode 0 draws no fill. */
function pathPaint(
  l: WrappedPdfiumModule,
  obj: number,
): { readonly fill: string | null; readonly stroke: string | null } {
  const mode = l.pdfium.wasmExports.malloc(24);
  try {
    if (!l.FPDFPath_GetDrawMode(obj, mode, mode + 4)) return { fill: null, stroke: null };
    const fills = (l.pdfium.getValue(mode, "i32") as number) !== 0;
    const strokes = (l.pdfium.getValue(mode + 4, "i32") as number) !== 0;
    const fill = fills
      ? colorOf(l, mode + 8, (r, g, b, a) => l.FPDFPageObj_GetFillColor(obj, r, g, b, a))
      : null;
    const stroke = strokes
      ? colorOf(l, mode + 8, (r, g, b, a) => l.FPDFPageObj_GetStrokeColor(obj, r, g, b, a))
      : null;
    return { fill: fill?.rgb ?? null, stroke: stroke?.rgb ?? null };
  } finally {
    l.pdfium.wasmExports.free(mode);
  }
}

function imagePx(
  l: WrappedPdfiumModule,
  obj: number,
): { readonly w: number; readonly h: number } | null {
  const size = l.pdfium.wasmExports.malloc(8);
  try {
    return l.FPDFImageObj_GetImagePixelSize(obj, size, size + 4)
      ? {
          w: l.pdfium.getValue(size, "i32") as number,
          h: l.pdfium.getValue(size + 4, "i32") as number,
        }
      : null;
  } finally {
    l.pdfium.wasmExports.free(size);
  }
}

const OBJECT_KINDS = ["text", "text", "path", "image", "shading", "form"] as const;

export function objects(l: WrappedPdfiumModule, page: number): ObjectsAnswer {
  const map = displayMap(l, page);
  const box = l.pdfium.wasmExports.malloc(16);
  try {
    const out = [];
    for (let i = 0; i < l.FPDFPage_CountObjects(page); i++) {
      const obj = l.FPDFPage_GetObject(page, i);
      const kind = OBJECT_KINDS[l.FPDFPageObj_GetType(obj)];
      if (kind === undefined || !l.FPDFPageObj_GetBounds(obj, box, box + 4, box + 8, box + 12))
        continue;
      const [left, bottom, right, top] = [0, 4, 8, 12].map(
        (k) => l.pdfium.getValue(box + k, "float") as number,
      );
      const paint = kind === "path" ? pathPaint(l, obj) : { fill: null, stroke: null };
      const outline = paint.stroke === null ? null : outlineOf(l, obj, map);
      out.push({
        index: i,
        kind,
        rect: map.rect(left ?? 0, bottom ?? 0, right ?? 0, top ?? 0),
        ...paint,
        ...(outline === null ? {} : { outline }),
        opaque: !l.FPDFPageObj_HasTransparency(obj),
        px: kind === "image" ? imagePx(l, obj) : null,
      });
    }
    return out;
  } finally {
    l.pdfium.wasmExports.free(box);
    map.free();
  }
}

/** FPDF_ANNOT_* subtypes, by number, as ISO 32000-2 names them. */
const ANNOT_KINDS = [
  "Unknown",
  "Text",
  "Link",
  "FreeText",
  "Line",
  "Square",
  "Circle",
  "Polygon",
  "PolyLine",
  "Highlight",
  "Underline",
  "Squiggly",
  "StrikeOut",
  "Stamp",
  "Caret",
  "Ink",
  "Popup",
  "FileAttachment",
  "Sound",
  "Movie",
  "Widget",
  "Screen",
  "PrinterMark",
  "TrapNet",
  "Watermark",
  "3D",
  "RichMedia",
  "XFAWidget",
  "Redact",
];

/** Runs `use` on each annotation of the page and closes it. */
function eachAnnot(l: WrappedPdfiumModule, page: number, use: (annot: number) => void): void {
  for (let i = 0; i < l.FPDFPage_GetAnnotCount(page); i++) {
    const annot = l.FPDFPage_GetAnnot(page, i);
    if (annot === 0) continue;
    try {
      use(annot);
    } finally {
      l.FPDFPage_CloseAnnot(annot);
    }
  }
}

export function annots(l: WrappedPdfiumModule, page: number): AnnotsAnswer {
  const map = displayMap(l, page);
  const box = l.pdfium.wasmExports.malloc(16);
  const out: { kind: string; rect: Rect; contents: string | null }[] = [];
  try {
    eachAnnot(l, page, (annot) => {
      const ok = l.FPDFAnnot_GetRect(annot, box);
      const [left, top, right, bottom] = [0, 4, 8, 12].map((k) =>
        ok ? (l.pdfium.getValue(box + k, "float") as number) : 0,
      );
      const contents = utf16(l, (b, n) => l.FPDFAnnot_GetStringValue(annot, "Contents", b, n));
      out.push({
        kind: ANNOT_KINDS[l.FPDFAnnot_GetSubtype(annot)] ?? "Unknown",
        rect: map.rect(left ?? 0, bottom ?? 0, right ?? 0, top ?? 0),
        contents: contents === "" ? null : contents,
      });
    });
    return out;
  } finally {
    l.pdfium.wasmExports.free(box);
    map.free();
  }
}

/** FPDF_FORMFIELD_* types, by number. */
const FIELD_KINDS = [
  "unknown",
  "button",
  "checkbox",
  "radio",
  "combo",
  "list",
  "text",
  "signature",
];

/**
 * The form layer's fields, each once with its widgets counted. A checkbox's or radio's value is the state of its
 * checked widget, as the form layer reads /AS, or "Off": what /V holds when the two agree.
 */
export function fields(l: WrappedPdfiumModule, d: OpenDoc): FieldsAnswer {
  const found = new Map<
    string,
    { fullName: string; kind: string; value: string; widgets: number }
  >();
  for (let p = 0; p < d.pageCount; p++) {
    withPage(l, d, p, (page) => {
      l.FORM_OnAfterLoadPage(page, d.form);
      try {
        eachAnnot(l, page, (annot) => {
          if (l.FPDFAnnot_GetSubtype(annot) !== 20) return;
          const fullName = utf16(l, (b, n) => l.FPDFAnnot_GetFormFieldName(d.form, annot, b, n));
          const kind = FIELD_KINDS[l.FPDFAnnot_GetFormFieldType(d.form, annot)] ?? "unknown";
          const field = found.get(fullName) ?? {
            fullName,
            kind,
            value: kind === "checkbox" || kind === "radio" ? "Off" : "",
            widgets: 0,
          };
          field.widgets++;
          if (kind !== "checkbox" && kind !== "radio")
            field.value = utf16(l, (b, n) => l.FPDFAnnot_GetFormFieldValue(d.form, annot, b, n));
          else if (l.FPDFAnnot_IsChecked(d.form, annot))
            field.value = utf16(l, (b, n) => l.FPDFAnnot_GetStringValue(annot, "AS", b, n));
          found.set(fullName, field);
        });
      } finally {
        l.FORM_OnBeforeClosePage(page, d.form);
      }
    });
  }
  return [...found.values()];
}
