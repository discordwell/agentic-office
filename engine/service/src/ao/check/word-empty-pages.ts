// Pages of a Word file with nothing on them, as its own marks make them: a page break, no words, and a second page
// break, or empty lines and a paragraph that begins on a new page. They are empty in whatever face the file is set, also
// where its pages cannot be drawn here. What a section that begins on a new page does after a page break is not told.
import type { OpenDocument } from "@agentic-office/contracts";
import type { Piece, ViewBlock } from "../../core/index.ts";
import { cut } from "./things.ts";
import { wordRead } from "./word-read.ts";

export interface EmptyPage {
  /** The words of the paragraph after it. */
  readonly before: string;
  /** Whether empty lines stand on it: the paragraph after it begins on a new page by itself. */
  readonly lines: boolean;
}

type Mark = "break" | "words" | "new page" | "end of section" | "empty";

const isBreak = (p: Piece): boolean => p.k === "object" && p.construct === "break.page" && p.label === "page break";
/** What a block of the text puts on its page, in order. */
function marksOf({ body, source }: ViewBlock): Mark[] {
  if (source.k === "sect") return ["end of section"];
  if (source.k !== "p" || source.para.cell !== undefined || (body.k === "text" && body.cell !== null)) return ["words"];
  const { para, pieces } = source.para;
  const held = pieces.flatMap((p): Mark[] => (isBreak(p) ? ["break"] : p.k === "break" || (p.k === "text" && p.text.trim() === "") ? [] : ["words"]));
  return [...(para.pageBreak === true ? (["new page"] as const) : []), ...(held.length === 0 ? (["empty"] as const) : held)];
}

export function emptyBetween(doc: OpenDocument): EmptyPage[] {
  const blocks = wordRead(doc).view.stories.find((s) => s.scope === "body")?.blocks ?? [];
  const found: EmptyPage[] = [];
  /** Since the last page break nothing but so many empty lines; null where words stand after it. */
  let since: number | null = null;
  let open: { readonly lines: boolean }[] = [];
  for (const b of blocks)
    for (const mark of marksOf(b)) {
      if (mark === "break" || mark === "new page") {
        if (since !== null && (mark === "break" || since > 0)) open.push({ lines: mark === "new page" });
        since = mark === "break" ? 0 : null;
      } else if (mark === "empty") since = since === null ? null : since + 1;
      else {
        if (mark === "words" && open.length > 0) {
          const before = b.body.k === "text" ? cut(b.body.text) : "";
          found.push(...open.map((o) => ({ ...o, before })));
        }
        open = [];
        since = null;
      }
    }
  return found;
}
