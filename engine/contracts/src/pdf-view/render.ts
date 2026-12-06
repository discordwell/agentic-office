// pdf.render's text: one legend per page, with each mark's anchor and its place in display-space points, and the fonts
// a viewer would substitute. fb names a field mark by its printed label, plain by its full name. No image reaches the
// model, so the legend names no pixel size or image tokens.
import type { CallRenderer } from "@agentic-office/tools";
import type { PdfRenderOutput, PdfViewSwitches } from "../pdf/projection.ts";
import { andList, at } from "./words.ts";

type Page = PdfRenderOutput["pages"][number];

function marksWord(p: Page): string {
  const kinds = [...new Set(p.marks.map((m) => `${m.kind}s`))];
  return kinds.length === 0 ? "none" : kinds.join(", ");
}

function markText(m: Page["marks"][number], arm: PdfViewSwitches): string {
  const name = m.name === null ? m.kind : arm.view === "plain" ? m.name : `"${m.name}"`;
  return `{${m.anchor}} ${name} at ${at(m.rect)}`;
}

function fontsLine(p: Page): string {
  return p.substituted.length === 0
    ? "fonts drawn: all embedded; none substituted"
    : `fonts drawn: not embedded, so a viewer draws a substitute: ${p.substituted.join(", ")}`;
}

function pageLines(o: PdfRenderOutput, p: Page, arm: PdfViewSwitches): string[] {
  return [
    `PAGE ${p.page} of "${o.doc}" · draft ${o.draft} · marks: ${marksWord(p)}`,
    ...(p.marks.length === 0 ? [] : [p.marks.map((m) => markText(m, arm)).join(" · ")]),
    fontsLine(p),
  ];
}

export function renderPdfRender(
  o: PdfRenderOutput,
  arm: PdfViewSwitches,
  r: CallRenderer,
): { readonly images: readonly Uint8Array[]; readonly legend: string } {
  const pages = o.pages.map((p) => String(p.page));
  const which = pages.length === 1 ? `page ${pages[0] ?? ""}` : `pages ${andList(pages)}`;
  const marked = o.pages.some((p) => p.marks.length > 0) ? " · marks match pdf_read anchors" : "";
  const next =
    o.next === null
      ? ""
      : ` · one call draws at most four pages · next: ${r.call("pdf.render", { ...o.next })}`;
  return {
    images: o.pages.map((p) => p.png),
    legend: [
      ...o.pages.flatMap((p) => pageLines(o, p, arm)),
      `END render · ${which}${marked}${next}`,
    ].join("\n"),
  };
}
