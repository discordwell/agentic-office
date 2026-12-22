// Ticks and signs of a PDF that viewers built on Poppler, Evince and Okular among them, leave out, since the file
// encodes their font as one of letters: PyMuPDF writes each tick it sets in a form's box so.
import { cut, fieldName, pageName, signsLostInPrint, signsLostOn, some, type Finding, type PdfRead } from "@agentic-office/service/ao/check";
import type { PdfLook } from "./parts.ts";

/** Where a sign is lost: a field by its name, or a page's own print. */
interface Lost {
  readonly fields: ReadonlyMap<string, string>;
  readonly pages: readonly string[];
  readonly fonts: ReadonlySet<string>;
}

function lostIn({ doc, model }: PdfRead): Lost {
  // Of a form that asks for it, those viewers draw each field anew, its tick too.
  const fields = model.form === null || model.form.needAppearances ? [] : model.form.fields;
  const on = fields.map((f) => ({ f, fonts: f.widgets.filter((w) => w.visible === "yes").flatMap((w) => [...signsLostOn(doc, w.ref)]) })).filter(({ fonts }) => fonts.length > 0);
  const notes = model.notes.filter((n) => !n.hidden).map((n) => ({ page: n.page, fonts: signsLostOn(doc, n.ref) }));
  const print = signsLostInPrint(doc);
  const at = model.pages.map((p, i) => ({ p, fonts: [...(print[i] ?? []), ...notes.filter((n) => n.page === p.key).flatMap((n) => [...n.fonts])] })).filter(({ fonts }) => fonts.length > 0);
  return { fields: new Map(on.map(({ f }) => [f.fullName, fieldName(f)])), pages: at.map(({ p }) => pageName(model, p)), fonts: new Set([...on, ...at].flatMap(({ fonts }) => fonts)) };
}

export function lostSigns({ was, now }: PdfLook): Finding[] {
  const { fields, pages, fonts } = lostIn(now);
  if (fonts.size === 0) return [];
  const old = was === null ? null : lostIn(was);
  const ticks = [...fields].filter(([name]) => old?.fields.has(name) !== true).map(([, words]) => `"${cut(words, 32)}"`);
  // A file whose own print had such signs was made with them.
  const print = old === null || old.pages.length === 0 ? pages : [];
  if (ticks.length === 0 && print.length === 0) return [];
  const where = [...(ticks.length === 0 ? [] : [`in the form's ${some(ticks)}`]), ...(print.length === 0 ? [] : [`on ${some(print)}`])].join(" and ");
  const named = [...fonts].map((f) => `/${f}`).join(" and ");
  return [
    {
      key: `signs lost ${where}`,
      at: "the file",
      seen: `the ticks or signs ${where} do not show in viewers built on Poppler, such as Evince and Okular: their font, ${named}, is given the encoding of a font of letters`,
      fix: `Once they are set, take /Encoding out of the dictionary of that font`,
      rank: 2,
    },
  ];
}
