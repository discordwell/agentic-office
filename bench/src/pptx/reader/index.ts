// The bench's PresentationML reader, on yauzl and saxes through the workbook reader's package layer. It never imports
// the core.
export type * from "./model.ts";
export { chartWords } from "./chart.ts";
export { readDeck } from "./presentation.ts";
export { paragraphText } from "./text.ts";
export { canon } from "./xml.ts";
