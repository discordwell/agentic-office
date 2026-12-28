// Typefaces of the machine lent to PDFium for a file's letters whose font is not in the file. PDFium's WebAssembly build
// sees no font folder and has the fourteen faces every reader has; for any other name it asks whoever set an
// FPDF_SYSFONTINFO (fpdf_sysfontinfo.h), and here that answers with the faces it was lent and none else.
import type { WrappedPdfiumModule } from "@embedpdf/pdfium";
import type { LentFace } from "@agentic-office/contracts";

/** The tag by which PDFium asks for a whole collection; 0 asks for a font alone. */
const COLLECTION = 0x74746366;
/** FPDF_SYSFONTINFO's version whose fonts are asked for by name and never listed. */
const BY_NAME = 2;
const WORD = 4;

/** A font's name without its blanks, and the family alone where a style follows a comma. */
const names = (name: string): string[] => {
  const bare = name.replace(/ /gu, "");
  return [bare, bare.split(",")[0] ?? bare];
};

const heap = (l: WrappedPdfiumModule): Uint8Array => (l.pdfium as unknown as { readonly HEAPU8: Uint8Array }).HEAPU8;

/** The bytes at an address up to the first 0, a character each. */
function textAt(l: WrappedPdfiumModule, at: number): string {
  const all = heap(l);
  return String.fromCharCode(...all.subarray(at, all.indexOf(0, at)));
}

/** Writes `from` where PDFium gave room for all of it or asks for its beginning, and says how long it is. */
function given(l: WrappedPdfiumModule, from: Uint8Array, at: number, room: number): number {
  if (at !== 0 && room > 0) heap(l).set(from.subarray(0, room), at);
  return from.length;
}

/** What a library was lent. PDFium keeps a face by the name it is given, so each round of them has names of its own. */
const lentTo = new WeakMap<object, { faces: readonly LentFace[]; round: number }>();

/** From now on `faces` draw the letters of the fonts they are lent for. No document may be open. */
export function lend(l: WrappedPdfiumModule, faces: readonly LentFace[]): void {
  const had = lentTo.get(l);
  if (had !== undefined) {
    had.faces = faces;
    had.round++;
    return;
  }
  const now = { faces, round: 0 };
  lentTo.set(l, now);
  const faceOf = (handle: number): LentFace | undefined => now.faces[handle - 1];
  const handleOf = (name: string): number => {
    const [asked] = names(name);
    return 1 + now.faces.findIndex(({ font }) => names(font).includes(asked ?? ""));
  };
  const isCollection = ({ file }: LentFace): boolean => new DataView(file.buffer, file.byteOffset).getUint32(0) === COLLECTION;
  // Each a function of its own: the build gives one function one place in its table, under its first signature.
  const nothing = (): (() => void) => () => undefined;
  const calls: readonly (readonly [call: (...args: readonly number[]) => number | void, signature: string])[] = [
    [nothing(), "vi"], // Release
    [nothing(), "vii"], // EnumFonts
    [(_self, _weight, _italic, _charset, _pitch, name = 0) => handleOf(textAt(l, name)), "iiiiiiii"], // MapFont
    [(_self, name = 0) => handleOf(textAt(l, name)), "iii"], // GetFont
    [
      (_self, handle = 0, table = 0, at = 0, room = 0) => {
        const face = faceOf(handle);
        if (face === undefined) return 0;
        if (table === 0) return given(l, face.file.subarray(face.start), at, room);
        return table === COLLECTION && isCollection(face) ? given(l, face.file, at, room) : 0;
      },
      "iiiiii",
    ], // GetFontData
    [(_self, handle = 0, at = 0, room = 0) => given(l, new TextEncoder().encode(`lent${now.round}-${handle}\0`), at, room), "iiiii"], // GetFaceName
    [() => 0, "iii"], // GetFontCharset
    [nothing(), "vii"], // DeleteFont
  ];
  const { pdfium } = l;
  const info = pdfium.wasmExports.malloc(WORD * (1 + calls.length));
  pdfium.setValue(info, BY_NAME, "i32");
  for (const [k, [call, signature]] of calls.entries()) pdfium.setValue(info + WORD * (1 + k), pdfium.addFunction(call as () => void, signature), "i32");
  l.FPDF_SetSystemFontInfo(info);
}
