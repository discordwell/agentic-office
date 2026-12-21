// core/pdf/pages: a page list written as a whole new file from the file's own pages and attached files' pages.
export {
  writePages,
  type PagesInput,
  type PagesRefusal,
  type PagesSource,
  type PagesWritten,
} from "./write.ts";
export { pageCountOf, pdfFrom, type PdfMade } from "./made.ts";
export { reordered } from "./reorder.ts";
