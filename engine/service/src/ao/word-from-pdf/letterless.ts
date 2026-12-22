// Signs a PDF draws and gives no letter for: its text says a control character, which a Word file cannot hold, as the
// pieces of a formula's tall bracket often are. A blank stands for each in the words the Word file is made from, and the
// receipt names the place.
import type { EngineDoc } from "@agentic-office/contracts";
import type { EngineChar } from "../../core/pdf/read/lines.ts";
import type { OnPage } from "./count.ts";
import { allChars, withChars } from "./other-chars.ts";

/** What XML 1.0 has no character for, but U+0002, as which PDFium gives the hyphen at a line's end. */
const LETTERLESS = /[\u0000\u0001\u0003-\u0008\u000b\u000c\u000e-\u001f\ufffe\uffff\p{Cs}]/u;
/** The words before a sign that say where it stands. */
const BEFORE = 3;

const letterless = (c: EngineChar): boolean => c.obj >= 0 && LETTERLESS.test(c.ch);

/** Where a page draws such signs, each run of them once, by the last words before it; "" for one no words stand before. */
function placesOn(chars: readonly EngineChar[], page: number): OnPage[] {
  const out: OnPage[] = [];
  let before = "";
  let inRun = false;
  for (const c of chars) {
    if (letterless(c)) {
      if (!inRun && c.alpha > 0 && c.mode !== 3)
        out.push({ page, text: before.trim().split(/\s+/u).slice(-BEFORE).join(" ") });
      inRun = true;
      continue;
    }
    before += c.ch === "\u0002" ? "-" : c.ch;
    if (c.ch.trim() !== "") inRun = false;
  }
  return out;
}

/** The engine with a blank for each such sign, and where they stood. */
export async function lettered(engine: EngineDoc): Promise<{ readonly engine: EngineDoc; readonly letterless: readonly OnPage[] }> {
  const pages = await allChars(engine);
  if (!pages.some((chars) => chars.some(letterless))) return { engine, letterless: [] };
  return {
    engine: withChars(engine, pages.map((chars) => chars.map((c) => (letterless(c) ? { ...c, ch: " " } : c)))),
    letterless: pages.flatMap((chars, k) => placesOn(chars, k + 1)),
  };
}
