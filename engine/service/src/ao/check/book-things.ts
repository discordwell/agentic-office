// The things of a workbook a person would miss, on each sheet and in the book, read from the model ao opens it with. A
// thing that hangs on cells names the words of its row or column, so that one deleted with its row is not missed.
import type { OpenDocument } from "@agentic-office/contracts";
import type { WorkbookModel } from "../../core/sml/index.ts";

export interface BookRead {
  readonly doc: OpenDocument;
  readonly model: WorkbookModel;
}
