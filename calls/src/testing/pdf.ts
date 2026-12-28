// Small PDFs for the tests of the calls: pages of words, each at its place from the top left corner of an A4 page, written
// by hand; and what the pages of a PDF show, and where its links and its bookmarks lead.
import type { ObjRef } from "@agentic-office/types";
import { walkContent } from "@agentic-office/service/core/pdf/content";
import { arrayOf, openObjects, refOf, type ObjectDoc, type PdfValue } from "@agentic-office/service/core/pdf/objects";
import { at, catalogOf, pageTree, resolve, textString } from "@agentic-office/service/core/pdf/read";

export type Words = readonly [text: string, x: number, y: number];
const [WIDTH, HEIGHT] = [595, 842];

export interface MadePdfOf {
  /** Each page's own keys, as "/Rotate 90". */
  readonly keys?: string;
  /** A bookmark to its first page. */
  readonly bookmark?: string;
}

/** A PDF of these pages. */
export function pdf(pages: readonly (readonly Words[])[], { keys = "", bookmark }: MadePdfOf = {}): Uint8Array {
  const first = 5;
  const bodies = [
    `<< /Type /Catalog /Pages 2 0 R${bookmark === undefined ? "" : " /Outlines 4 0 R"} >>`,
    `<< /Type /Pages /Kids [${pages.map((_, k) => `${first + 2 * k} 0 R`).join(" ")}] /Count ${pages.length} >>`,
    "<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica /Encoding /WinAnsiEncoding >>",
    bookmark === undefined ? "null" : `<< /Type /Outlines /First ${first + 2 * pages.length} 0 R /Last ${first + 2 * pages.length} 0 R /Count 1 >>`,
    ...pages.flatMap((words, k) => {
      const data = words.map(([text, x, y]) => `BT /F1 12 Tf ${x} ${HEIGHT - y} Td (${text}) Tj ET`).join("\n");
      return [
        `<< /Type /Page /Parent 2 0 R /MediaBox [0 0 ${WIDTH} ${HEIGHT}] ${keys} /Resources << /Font << /F1 3 0 R >> >> /Contents ${first + 2 * k + 1} 0 R >>`,
        `<< /Length ${data.length} >>\nstream\n${data}\nendstream`,
      ];
    }),
    ...(bookmark === undefined ? [] : [`<< /Title (${bookmark}) /Parent 4 0 R /Dest [${first} 0 R /Fit] >>`]),
  ];
  let text = "%PDF-1.7\n";
  const offsets = bodies.map((body, k) => {
    const from = text.length;
    text += `${k + 1} 0 obj\n${body}\nendobj\n`;
    return from;
  });
  const xref = text.length;
  text += `xref\n0 ${bodies.length + 1}\n0000000000 65535 f\r\n${offsets.map((o) => `${String(o).padStart(10, "0")} 00000 n\r\n`).join("")}trailer\n<< /Size ${bodies.length + 1} /Root 1 0 R >>\nstartxref\n${xref}\n%%EOF\n`;
  return Uint8Array.from(text, (c) => c.charCodeAt(0));
}

async function opened(bytes: Uint8Array): Promise<ObjectDoc> {
  const r = await openObjects(bytes);
  if (!r.ok) throw new Error(r.refusal.reason);
  return r.doc;
}

function streamsOf(doc: ObjectDoc, page: ReturnType<typeof pageTree>[number]): ObjRef[] {
  const contents = resolve(doc, page.dict.get("Contents") ?? null);
  return contents?.t === "array" ? contents.v.flatMap((v) => refOf(v) ?? []) : [refOf(page.dict.get("Contents") ?? null)].flatMap((r) => r ?? []);
}

export interface PageSeen {
  /** Each piece of words as it is drawn, with its place in the page's own space, from the bottom left corner. */
  readonly words: readonly { readonly text: string; readonly x: number; readonly y: number }[];
  /** The pages, from 1, that its links lead to. */
  readonly links: readonly number[];
}

export async function pagesSeen(bytes: Uint8Array): Promise<PageSeen[]> {
  const doc = await opened(bytes);
  const pages = pageTree(doc);
  const numberOf = (dest: PdfValue | null): number => pages.findIndex((p) => p.ref === refOf(arrayOf(dest)?.[0])) + 1;
  return pages.map((page) => {
    const words: { text: string; x: number; y: number }[] = [];
    walkContent(doc, streamsOf(doc, page).map((r) => doc.decoded(r)), page.resources, {
      show: (s) => void words.push({ text: s.glyphs.map((g) => s.state.font?.char(g.code) ?? "").join(""), x: s.start[4], y: s.start[5] }),
      mark: () => undefined,
      paint: () => undefined,
      enters: () => true,
    });
    const links = (arrayOf(resolve(doc, page.dict.get("Annots") ?? null)) ?? []).map((a) => numberOf(at(doc, a, "Dest")));
    return { words, links };
  });
}

/** How light the last words of each page are drawn, 0 for black to 1. */
export async function shades(bytes: Uint8Array): Promise<(number | null)[]> {
  const doc = await opened(bytes);
  return pageTree(doc).map((page) => {
    let light: number | null = null;
    walkContent(doc, streamsOf(doc, page).map((r) => doc.decoded(r)), page.resources, { show: (s) => void (light = s.state.light), mark: () => undefined, paint: () => undefined, enters: () => true });
    return light;
  });
}

export interface BookmarkSeen {
  readonly title: string;
  readonly page: number;
  readonly under: readonly BookmarkSeen[];
}

export async function bookmarksSeen(bytes: Uint8Array): Promise<BookmarkSeen[]> {
  const doc = await opened(bytes);
  const pages = pageTree(doc);
  const chain = (first: PdfValue | null): BookmarkSeen[] => {
    const out: BookmarkSeen[] = [];
    for (let item = first; item !== null; item = at(doc, item, "Next")) {
      const title = at(doc, item, "Title");
      const dest = at(doc, item, "Dest");
      out.push({ title: title?.t === "str" ? textString(title.v) : "", page: pages.findIndex((p) => p.ref === refOf(arrayOf(dest)?.[0])) + 1, under: chain(at(doc, item, "First")) });
    }
    return out;
  };
  return chain(at(doc, at(doc, catalogOf(doc), "Outlines"), "First"));
}
