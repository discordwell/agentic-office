// An open PDF whose pages answer other characters than PDFium gives, all else as PDFium has it.
import type { EngineDoc } from "@agentic-office/contracts";
import type { EngineChar } from "../../core/pdf/read/lines.ts";

export const withChars = (engine: EngineDoc, pages: readonly (readonly EngineChar[])[]): EngineDoc => ({
  pageCount: engine.pageCount,
  chars: (k) => (pages[k] === undefined ? engine.chars(k) : Promise.resolve(pages[k])),
  objects: (k) => engine.objects(k),
  formFields: () => engine.formFields(),
  annots: (k) => engine.annots(k),
  render: (k, o) => engine.render(k, o),
  close: () => engine.close(),
});

/** Every page's characters. */
export const allChars = (engine: EngineDoc): Promise<(readonly EngineChar[])[]> =>
  Promise.all(Array.from({ length: engine.pageCount }, (_, k) => engine.chars(k)));
