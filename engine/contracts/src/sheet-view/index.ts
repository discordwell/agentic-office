// @agentic-office/contracts/sheet-view: the X-A and X-B renderers of a SheetProjection and a FindOutput. One
// function per result, so the tools, the CLI and the tests read the same text from one value.
export { isText, readsAsLiteral, TEXT_FLAG } from "./cells.ts";
export { renderFind, regionKey } from "./find.ts";
export { renderSheetProjection, renderWorkbookMap } from "./read.ts";
