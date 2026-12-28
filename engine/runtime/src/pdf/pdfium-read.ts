// What PDFium reads of an open page, run inside its worker: characters with their boxes, fonts, sizes and render
// modes; page objects; annotations; and the form layer's fields. Boxes leave in display space: points, the crop box
// with /Rotate applied, origin at the top left.
import type { WrappedPdfiumModule } from "@embedpdf/pdfium";
import type { Rect } from "@agentic-office/types";
import { blanksInWords, type Glyph } from "./pdfium-blanks.ts";
import { float64, int32 } from "./pdfium-direct.ts";
import type { AnnotsAnswer, CharsAnswer, FieldsAnswer, ObjectsAnswer } from "./pdfium-jobs.ts";
import { drawnGlyph, settingOf, sizesOf, type Setting } from "./pdfium-glyph.ts";
import { layersOf, objectIndex, utf16, utf8 } from "./pdfium-marks.ts";
import { filledOf, outlineOf } from "./pdfium-path.ts";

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
    return [int32(l, out) / UNITS, int32(l, out + 4) / UNITS];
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

type Placed = Pick<CharsAnswer[number], "rect" | "origin"> & Pick<Glyph, "at">;

/** Character `i` of text page `t`: its box and origin on the display `m`, its origin on the page; `at` holds 48 bytes. */
function placed(l: WrappedPdfiumModule, t: number, i: number, at: number, m: DisplayMap): Placed {
  l.FPDFText_GetCharBox(t, i, at, at + 8, at + 16, at + 24);
  const has = l.FPDFText_GetCharOrigin(t, i, at + 32, at + 40);
  const [left, right, bottom, top] = [float64(l, at), float64(l, at + 8), float64(l, at + 16), float64(l, at + 24)];
  const from: [number, number] = has ? [float64(l, at + 32), float64(l, at + 40)] : [left, bottom];
  const [x, y] = m.point(from[0], from[1]);
  return { rect: m.rect(left, bottom, right, top), origin: { x, y }, at: from };
}

interface OfObject {
  readonly look: Pick<CharsAnswer[number], "font" | "mode" | "color" | "alpha" | "weight" | "angle">;
  readonly setting: Setting;
}

/** What the characters one text object draws share, read from character `i` of text page `t`; `box` holds 24 bytes. */
function ofObject(l: WrappedPdfiumModule, t: number, i: number, obj: number, box: number): OfObject {
  const fill = colorOf(l, box, (r, g, b, a) => l.FPDFText_GetFillColor(t, i, r, g, b, a));
  const setting = settingOf(l, t, i, box);
  const angle = Math.round((l.FPDFText_GetCharAngle(t, i) * 180) / Math.PI);
  const look = {
    font: utf8(l, (b, n) => l.FPDFText_GetFontInfo(t, i, b, n, 0)),
    mode: obj === 0 ? -1 : l.FPDFTextObj_GetTextRenderMode(obj),
    color: fill?.rgb ?? "#000000",
    alpha: fill?.alpha ?? 255,
    weight: l.FPDFText_GetFontWeight(t, i),
    angle: setting.turned ? (angle + 180) % 360 : angle,
  };
  return { look, setting };
}

/**
 * A page's characters, those PDFium generates inside a word left out. A text that a mark says for several objects is
 * given once, with the first of them: PDFium gives it again where another object stands between two of them on the line.
 */
export function chars(l: WrappedPdfiumModule, page: number): CharsAnswer {
  const text = l.FPDFText_LoadPage(page);
  const map = displayMap(l, page);
  const box = l.pdfium.wasmExports.malloc(48);
  try {
    const objects = objectIndex(l, page);
    const out = [];
    const glyphs: Glyph[] = [];
    const sized: Parameters<typeof sizesOf>[0][number][] = [];
    const shared = new Map<number, OfObject>();
    const spokenBy = new Map<number, number>();
    const count = l.FPDFText_CountChars(text);
    for (let i = 0; i < count; i++) {
      const obj = l.FPDFText_GetTextObject(text, i);
      const info = obj === 0 ? undefined : objects.get(obj);
      const spoken = info?.spoken ?? 0;
      if (spoken !== 0 && spokenBy.get(spoken) !== undefined && spokenBy.get(spoken) !== obj) continue;
      if (spoken !== 0) spokenBy.set(spoken, obj);
      const { rect, origin, at } = placed(l, text, i, box, map);
      const code = l.FPDFText_GetUnicode(text, i);
      // A typeface whose tables name a letter by its code in the file alone gives numbers that are no letter, told as one that has none.
      const ch = code >= 0 && code <= 0x10ffff ? String.fromCodePoint(code) : "\0";
      // A blank PDFium generates names the object beside it and has a setting of its own.
      const apart = obj === 0 || ch.trim() === "";
      const own = (apart ? undefined : shared.get(obj)) ?? ofObject(l, text, i, obj, box);
      if (!apart) shared.set(obj, own);
      const glyph = drawnGlyph(l, text, i, code, own.setting, box);
      glyphs.push({ ch, generated: obj === 0, at, ...glyph });
      // A letter of a typeface that the file only names has no shape here, and a box of no height: an em stands for it.
      const flat = obj !== 0 && !apart && own.setting.level && own.look.angle === 0 && rect.bottom - rect.top < 0.05;
      // A font of drawings has no name.
      sized.push({ font: own.setting.font, size: glyph.size, height: obj === 0 || own.look.font !== "" ? 0 : rect.bottom - rect.top });
      out.push({
        ch,
        rect: flat ? { ...rect, top: origin.y - 0.8 * glyph.size, bottom: origin.y + 0.2 * glyph.size } : rect,
        size: glyph.size,
        ...own.look,
        obj: info?.index ?? -1,
        origin,
        mcid: info?.mcid ?? -1,
        artifact: info?.artifact ?? false,
        ...(info === undefined || info.layers.length === 0 ? {} : { layers: info.layers }),
      });
    }
    const sizes = sizesOf(sized);
    const inWords = blanksInWords(glyphs.map((g, i) => ({ ...g, size: sizes[i] ?? g.size })));
    return out.flatMap((c, i) => (inWords.has(i) ? [] : [{ ...c, size: sizes[i] ?? c.size }]));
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
      const layers = layersOf(l, obj);
      const rect = map.rect(left ?? 0, bottom ?? 0, right ?? 0, top ?? 0);
      const filled = paint.fill === null ? null : filledOf(l, obj, map, rect);
      const bars = paint.stroke === null ? (filled?.bars ?? null) : null;
      const drawn = (at: Rect) => ({
        index: i,
        kind,
        rect: at,
        ...paint,
        ...(outline === null ? {} : { outline }),
        ...(bars !== null || filled === null || filled.solid ? {} : { solid: false as const }),
        opaque: !l.FPDFPageObj_HasTransparency(obj),
        px: kind === "image" ? imagePx(l, obj) : null,
        ...(layers.length === 0 ? {} : { layers }),
      });
      out.push(...(bars ?? [rect]).map(drawn));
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
export function fields(l: WrappedPdfiumModule, d: OpenDoc, on?: readonly number[]): FieldsAnswer {
  const found = new Map<
    string,
    { fullName: string; kind: string; value: string; widgets: number }
  >();
  for (const p of on ?? Array.from({ length: d.pageCount }, (_, k) => k)) {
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
