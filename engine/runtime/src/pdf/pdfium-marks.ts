// What holds a page object in its page's content, run inside PDFium's worker: the marked content around it, the form
// XObjects that draw it and the layers it stands on. And the strings PDFium writes, which it is read by.
import type { WrappedPdfiumModule } from "@embedpdf/pdfium";

export function utf8(l: WrappedPdfiumModule, read: (buffer: number, size: number) => number): string {
  const size = 512;
  const buffer = l.pdfium.wasmExports.malloc(size);
  try {
    return read(buffer, size) > 0 ? l.pdfium.UTF8ToString(buffer) : "";
  } finally {
    l.pdfium.wasmExports.free(buffer);
  }
}

/** A UTF-16LE string PDFium writes after it says how many bytes it needs. */
export function utf16(l: WrappedPdfiumModule, read: (buffer: number, size: number) => number): string {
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
  readonly layers: readonly string[];
  /** The mark whose /ActualText is read in place of what the object draws, by its handle; 0 for none. */
  readonly spoken: number;
}

/** The marks that hold a page object, by name, the outermost first. */
function marksOf(l: WrappedPdfiumModule, obj: number): { readonly mark: number; readonly name: string }[] {
  const needed = l.pdfium.wasmExports.malloc(4);
  const nameOf = (mark: number): string =>
    utf16(l, (b, n) =>
      l.FPDFPageObjMark_GetName(mark, b, n, needed) ? (l.pdfium.getValue(needed, "i32") as number) : 0,
    );
  try {
    return Array.from({ length: l.FPDFPageObj_CountMarks(obj) }, (_, i) => l.FPDFPageObj_GetMark(obj, i))
      .filter((mark) => mark !== 0)
      .map((mark) => ({ mark, name: nameOf(mark) }));
  } finally {
    l.pdfium.wasmExports.free(needed);
  }
}

/** The /Name of the group a mark names, its bytes as they stand, a character each: PDFium reads no text encoding here. */
function groupName(l: WrappedPdfiumModule, mark: number): string {
  const needed = l.pdfium.wasmExports.malloc(4);
  let buffer = 0;
  try {
    if (!l.FPDFPageObjMark_GetParamBlobValue(mark, "Name", 0, 0, needed)) return "";
    const size = l.pdfium.getValue(needed, "i32") as number;
    buffer = l.pdfium.wasmExports.malloc(size);
    l.FPDFPageObjMark_GetParamBlobValue(mark, "Name", buffer, size, needed);
    return Array.from({ length: size }, (_, k) =>
      String.fromCharCode((l.pdfium.getValue(buffer + k, "i8") as number) & 255),
    ).join("");
  } finally {
    l.pdfium.wasmExports.free(needed);
    if (buffer !== 0) l.pdfium.wasmExports.free(buffer);
  }
}

/** The layers (optional content groups) whose /OC marks hold a page object, by name. */
const layersIn = (l: WrappedPdfiumModule, marks: ReturnType<typeof marksOf>): string[] =>
  marks.flatMap(({ mark, name }) => (name === "OC" ? [groupName(l, mark)] : [])).filter((n) => n !== "");
export const layersOf = (l: WrappedPdfiumModule, obj: number): string[] => layersIn(l, marksOf(l, obj));

/** What PDFium answers of an entry that is a string. */
const STRING = 3;
/** The innermost of the marks that has an /ActualText; 0 for none. */
const spokenIn = (l: WrappedPdfiumModule, marks: ReturnType<typeof marksOf>): number =>
  marks.findLast(({ mark }) => l.FPDFPageObjMark_GetParamValueType(mark, "ActualText") === STRING)?.mark ?? 0;

/**
 * Each page object's handle, those inside form XObjects included, with the page-order index of the top-level object
 * that draws it, its marked-content id (the drawing form's when it has none), whether an Artifact mark holds it, and
 * the layers it and the forms that draw it stand on, and the mark that says what it reads as.
 */
export function objectIndex(l: WrappedPdfiumModule, page: number): Map<number, ObjectInfo> {
  const out = new Map<number, ObjectInfo>();
  const visit = (obj: number, outer: ObjectInfo | null, index: number, depth: number): void => {
    const own = l.FPDFPageObj_GetMarkedContentID(obj);
    const marks = marksOf(l, obj);
    const info = {
      index: outer?.index ?? index,
      mcid: own >= 0 ? own : (outer?.mcid ?? -1),
      artifact: (outer?.artifact ?? false) || marks.some((m) => m.name === "Artifact"),
      layers: [...(outer?.layers ?? []), ...layersIn(l, marks)],
      spoken: spokenIn(l, marks),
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
