// core/pdf/objects: the PDF core's object layer. Its own cross-reference reader finds revisions by the /Prev
// chain; an encrypted file opens only under the standard handler at revision 4 with an empty user password (crypt/),
// decrypted as it is read, and the engines get its plain twin; pdf-lib parses the bodies, which leave as PdfValue;
// append writes one update of the named objects only.
export {
  ALLOWED_KEYS,
  checkNamedObjects,
  checkPrefix,
  checkXref,
  drawnBy,
  newestObjects,
  type ObjectCheck,
} from "./checks.ts";
export { OUR_UPDATE, ourRevision } from "./append.ts";
export { AUTO_SIZES, DA_FLOOR, daResized, daSize, withDaSize } from "./da.ts";
export { newRef } from "./doc.ts";
export { encryptionOf, type Encryption } from "./encrypt.ts";
export { grownFrom, MULTILINE, NO_FORM, sameBox, type FormOwn } from "./form-own.ts";
export { fileKind, type PdfFileKind } from "./kind.ts";
export type { ObjectChange, ObjectDoc, XrefFacts } from "./layer.ts";
export {
  openObjects,
  pastLimit,
  openPdfFile,
  type ObjectsOpened,
  type PdfOpened,
  type PdfOpenLimits,
} from "./open.ts";
export type { RevisionSpan } from "./revisions.ts";
export { wholeFile } from "./rewrite.ts";
export {
  arrayOf,
  bytesOf,
  changedKeys,
  dictOf,
  keyOf,
  nameOf,
  numOf,
  objRef,
  PDF_NULL,
  pdfArray,
  pdfBool,
  pdfDict,
  pdfLatin1,
  pdfName,
  pdfNum,
  pdfRef,
  pdfStr,
  pdfStream,
  refOf,
  refParts,
  sameValue,
  withKey,
  type PdfDict,
  type PdfValue,
} from "./value.ts";
export { readXref, type XrefChain, type XrefForm } from "./xref.ts";
