// core/pdf/pages: a page list written as a whole new file from the file's own pages and attached files' pages.
export { writePages, type PagesWritten } from "./write.ts";
export type { PagesInput, PagesRefusal, PagesSource } from "./slots.ts";
export { blankSource } from "./blank.ts";
export { catalogLeft } from "./catalog.ts";
export { pagesIn, spansOf, type PageSpan } from "./asked.ts";
export { pageCountOf, pdfFrom, type PageGiver, type PdfFront, type PdfMade } from "./made.ts";
export { pastLimit } from "../objects/index.ts";
export { reordered } from "./reorder.ts";
export { infoOf } from "./about.ts";
