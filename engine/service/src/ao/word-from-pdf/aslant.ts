// Words a PDF sets aslant, as a watermark across its page ("DRAFT"): the reader's lines run across the page or a
// quarter turn from it, so such letters would each be a line, or stand among the words they cross. They are read apart,
// left out of the pages the Word file is made from, and named in the receipt.
import type { EngineDoc } from "@agentic-office/contracts";
import type { EngineChar } from "../../core/pdf/read/lines.ts";
import type { OnPage } from "./count.ts";

/** Further off a quarter turn than a page scanned askew stands (inferred). */
const ASKEW = 10;

const aslant = (c: EngineChar): boolean => Math.abs(c.angle - 90 * Math.round(c.angle / 90)) > ASKEW;

/** The words of slanted characters, in the order the page draws them: a drawn blank or a gap of its width parts two. */
function wordsOf(chars: readonly EngineChar[], page: number): OnPage[] {
  let text = "";
  let last: EngineChar | null = null;
  for (const c of chars) {
    if (c.ch.trim() !== "" && last !== null) {
      const far = Math.hypot(c.origin.x - last.origin.x, c.origin.y - last.origin.y) > 1.3 * c.size;
      if (far && !text.endsWith(" ")) text += " ";
    }
    text += c.ch.trim() === "" ? " " : c.ch;
    if (c.ch.trim() !== "") last = c;
  }
  const words = text.replace(/\s+/gu, " ").trim();
  return words === "" ? [] : [{ page, text: words }];
}

/** The engine without the pages' slanted characters, and their words by page. */
export async function upright(engine: EngineDoc): Promise<{ readonly engine: EngineDoc; readonly aslant: readonly OnPage[] }> {
  const pages = await Promise.all(Array.from({ length: engine.pageCount }, (_, k) => engine.chars(k)));
  const words = pages.flatMap((chars, k) => wordsOf(chars.filter((c) => c.obj >= 0 && c.alpha > 0 && c.mode !== 3 && aslant(c)), k + 1));
  if (words.length === 0) return { engine, aslant: [] };
  const kept = pages.map((chars) => chars.filter((c) => c.obj < 0 || !aslant(c)));
  return {
    engine: {
      pageCount: engine.pageCount,
      chars: (k) => (kept[k] === undefined ? engine.chars(k) : Promise.resolve(kept[k])),
      objects: (k) => engine.objects(k),
      formFields: () => engine.formFields(),
      annots: (k) => engine.annots(k),
      render: (k, o) => engine.render(k, o),
      close: () => engine.close(),
    },
    aslant: words,
  };
}
