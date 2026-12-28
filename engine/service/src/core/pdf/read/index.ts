// core/pdf/read: the PDF model a session holds. Pages and what they inherit, lines and blocks from PDFium's
// characters, text kinds, fonts with fsType, notes, the outline, attachments, tags, scripts, hidden and kept facts.
// Signatures and rights are core/pdf/sig's; the form is core/pdf/form's, through PdfFormReader.
export { cellsOf, segmentsOf, SLACK, type Seg } from "./cells.ts";
export { tableCells } from "./table-cells.ts";
export { columnSets, columnsOf, type ColumnItem, type Columns, type ColumnSet } from "./columns.ts";
export { isWidget, terminalFields } from "./fields.ts";
export { formOwnOf } from "./form-own.ts";
export { fontFact, fsTypeOf } from "./fonts.ts";
export { xfaPackets } from "./kept.ts";
export { layerNames } from "./layers-off.ts";
export type { EngineChar } from "./lines.ts";
export { isGenerated } from "./spaces.ts";
export type {
  Drawn,
  FormRead,
  Inherited,
  PageBoxes,
  PageImage,
  PageModel,
  PageMark,
  PastEdge,
  PagePlace,
  PageAnswer,
  PageStamp,
  PdfAnchorKey,
  PdfAnchors,
  PdfFormInput,
  PdfFormReader,
  PdfMeta,
  PdfModel,
  PdfPieceName,
  PdfScripts,
  Revision,
  TerminalField,
  TextBlock,
  TextLine,
  TextSpan,
} from "./model.ts";
export { readMeta, xmpOf } from "./meta.ts";
export { keptReads } from "./reuse.ts";
export { openPdf, openPdfToRead, plainable, shownAgain, shownDoc } from "./open.ts";
export {
  boxOf,
  displaySize,
  pageListing,
  pageTree,
  sizeName,
  toDisplay,
  toDisplayPoint,
  type PageNode,
} from "./pages.ts";
export { readPdf, type PdfReadParts } from "./read.ts";
export { readLinks, wordsIn, type PageLink } from "./links.ts";
export { annotsOf, OURS, quadsOf, textUnder, type AnnotRef } from "./notes.ts";
export { arrayAt, at, catalogOf, nameAt, nameText, nameTree, numAt, numbers, pdfDate, resolve, textAt, textString } from "./values.ts";
export { readStructTree } from "./tagged.ts";
