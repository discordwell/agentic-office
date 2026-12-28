// A block's text as its page's file prints it (projection/pages.ts), each character with PDFium's character that is
// it, so a change of the text says which letters of the page it changes.
import { CONTROL_PDF_VIEW, type PageView } from "@agentic-office/contracts";
import {
  tableCells,
  type EngineChar,
  type PageModel,
  type PdfModel,
  type TextBlock,
  type TextLine,
} from "../read/index.ts";
import { foldOf, keptLines } from "../projection/fold.ts";
import { lineText, pageView } from "../projection/pages.ts";

/** A printed character: PDFium's index of it, and the page's line it is on. */
export interface PrintedChar {
  readonly i: number;
  readonly line: number;
}
export interface PrintedBlock {
  readonly view: PageView["blocks"][number];
  readonly text: string;
  /** For each UTF-16 unit of the text its character; null for a blank and for what the file puts between cells. */
  readonly at: readonly (PrintedChar | null)[];
  /** The file parts the cells of its rows with " | ", and its rows, or a heading's lines, with " · ". */
  readonly parted: boolean;
  /** Its lines as they stand on the page, each cell's together. */
  readonly cells: readonly (readonly number[])[];
}

/** PDFium's characters of a line, in the order its text has them; null where one cannot be told. */
export function lineChars(line: TextLine, chars: readonly EngineChar[]): number[] | null {
  const out: number[] = [];
  for (const s of line.spans) {
    const free = new Set(Array.from({ length: s.chars.count }, (_, k) => s.chars.first + k));
    for (let u = 0; u < s.text.length;) {
      const ch = String.fromCodePoint(s.text.codePointAt(u) ?? 32);
      const x0 = s.xs[2 * u];
      if (ch.trim() !== "") {
        const i = [...free].find((k) => {
          const c = chars[k];
          const said = c?.ch === "\u0002" ? "-" : c?.ch;
          return said === s.text.slice(u, u + (said?.length ?? 0)) && Math.abs((c?.rect.x0 ?? 0) - (x0 ?? 0)) < 0.01;
        });
        if (i === undefined) return null;
        free.delete(i);
        out.push(i);
        u += chars[i]?.ch.length ?? 1;
      } else u += ch.length;
    }
  }
  return out;
}

interface Text {
  readonly text: string;
  readonly at: readonly (PrintedChar | null)[];
}
const between = (text: string): Text => ({ text, at: [...text].map(() => null) });

function joined(parts: readonly Text[], by: string): Text {
  const all = parts.flatMap((p, k) => (k === 0 ? [p] : [between(by), p]));
  return { text: all.map((p) => p.text).join(""), at: all.flatMap((p) => p.at) };
}

/** A line's text, each letter of it with its character; null where the two do not agree. */
function lineOf(page: PageModel, k: number, text: string, chars: readonly EngineChar[]): Text | null {
  const l = page.lines[k];
  const list = l === undefined ? null : lineChars(l, chars);
  if (list === null) return null;
  const at: (PrintedChar | null)[] = [];
  let n = 0;
  while (at.length < text.length) {
    if (/\s/u.test(text[at.length] ?? "")) {
      at.push(null);
      continue;
    }
    const i = list[n++];
    if (i === undefined) return null;
    for (let u = 0; u < (chars[i]?.ch.length ?? 1); u++) at.push({ i, line: k });
  }
  return n === list.length ? { text, at } : null;
}

function blockText(page: PageModel, b: TextBlock, kept: readonly number[], chars: readonly EngineChar[]): Text | null {
  const all = (lines: readonly number[], text: (l: TextLine) => string): Text[] | null => {
    const out = lines.flatMap((k) => {
      const l = page.lines[k];
      const t = l === undefined ? "" : text(l);
      return t === "" ? [] : [lineOf(page, k, t, chars)];
    });
    return out.some((x) => x === null) ? null : out.flatMap((x) => x ?? []);
  };
  if (b.kind === "table") {
    const rows = tableCells(page.lines, kept).map((r) => r.map((c) => all(c, lineText)));
    if (rows.flat().includes(null)) return null;
    return joined(rows.map((r) => joined(r.map((c) => joined(c ?? [], " ")), " | ")), " · ");
  }
  const lines = all(kept, b.kind === "heading" ? lineText : (l) => l.text);
  return lines === null ? null : joined(lines, b.kind === "heading" ? " · " : " ");
}

/**
 * The blocks of page `index` (from 0) as its file prints them, in the file's order; null for one whose letters cannot
 * be told on the page, and for the form's area, whose words are not in the file.
 */
export function printedBlocks(
  model: PdfModel,
  index: number,
  chars: readonly EngineChar[],
  plain = false,
): (PrintedBlock | null)[] {
  const page = model.pages[index];
  if (page === undefined) return [];
  const fold = page.formArea === null || plain ? null : foldOf(model, index);
  return pageView(model, index, plain ? { ...CONTROL_PDF_VIEW, view: "plain" } : CONTROL_PDF_VIEW, true).blocks.map((view) => {
    const b = page.blocks.find((x) => x.anchor === view.anchor);
    if (b === undefined || view.kind === "form_area") return null;
    const kept = fold === null ? b.lines : keptLines(b, fold);
    const t = blockText(page, b, kept, chars);
    if (t === null || t.text !== view.text) return null;
    const table = b.kind === "table";
    const cells = table ? tableCells(page.lines, kept).flat() : [kept];
    return { view, text: t.text, at: t.at, parted: table || b.kind === "heading", cells };
  });
}
