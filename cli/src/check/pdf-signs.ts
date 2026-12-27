// Ticks, signs and answers of a PDF that viewers built on Poppler, Evince and Okular among them, leave out, since the
// file encodes their font as one of letters, as PyMuPDF writes each tick it sets in a form's box, or since the form does
// not list it: PyMuPDF has a drop-down it fills name Helvetica as /Helv, whatever font it had.
import type { FieldModel } from "@agentic-office/contracts";
import { answerOf, choiceAnew, cut, fieldBefore, fieldName, fontsListed, pageName, showsElse, signsLostInPrint, signsLostOn, some, ticksLostAnew, type Finding, type PdfRead } from "@agentic-office/service/ao/check";
import type { PdfLook } from "./parts.ts";

/** Where a sign is lost: a field by its name, or a page's own print. */
interface Lost {
  readonly fields: ReadonlyMap<string, string>;
  readonly pages: readonly string[];
  readonly fonts: ReadonlySet<string>;
}

function lostIn({ doc, model }: PdfRead): Lost {
  // Of a form that asks for it, those viewers draw each field anew, its tick too (lostAnew).
  const fields = model.form === null || model.form.needAppearances ? [] : model.form.fields;
  const on = fields.map((f) => ({ f, fonts: f.widgets.filter((w) => w.visible === "yes").flatMap((w) => [...signsLostOn(doc, w.ref)]) })).filter(({ fonts }) => fonts.length > 0);
  const notes = model.notes.filter((n) => !n.hidden).map((n) => ({ page: n.page, fonts: signsLostOn(doc, n.ref) }));
  const print = signsLostInPrint(doc);
  const at = model.pages.map((p, i) => ({ p, fonts: [...(print[i] ?? []), ...notes.filter((n) => n.page === p.key).flatMap((n) => [...n.fonts])] })).filter(({ fonts }) => fonts.length > 0);
  return { fields: new Map(on.map(({ f }) => [f.fullName, fieldName(f)])), pages: at.map(({ p }) => pageName(model, p)), fonts: new Set([...on, ...at].flatMap(({ fonts }) => fonts)) };
}

const isTicked = (f: FieldModel): boolean => f.kind === "checkbox" && f.value.v === "state" && f.value.on && f.widgets.some((w) => w.visible === "yes");

/** The ticks of a form that asks for its fields to be drawn anew, where those viewers find no font for them in it. */
function lostAnew(was: PdfRead | null, now: PdfRead): Finding[] {
  const why = now.model.form?.needAppearances === true ? ticksLostAnew(now.doc) : null;
  if (why === null) return [];
  const before = fieldBefore(was, now);
  const had = (f: FieldModel): boolean => { const old = before(f); return old !== undefined && isTicked(old); };
  const ticks = (now.model.form?.fields ?? []).filter((f) => isTicked(f) && !had(f));
  if (ticks.length === 0) return [];
  const [seen, fix] =
    why === "absent"
      ? ["has no font for a tick, /ZaDb, among its fonts", "Put ZapfDingbats among the form's fonts (/AcroForm /DR /Font) as /ZaDb, with no /Encoding, and leave the ticks' own drawings (/AP) as they are"]
      : ["gives its font for ticks, /ZaDb, the encoding of a font of letters", "Take /Encoding out of /ZaDb among the form's fonts (/AcroForm /DR /Font)"];
  return [
    {
      key: `ticks lost anew ${ticks.map((f) => f.fullName).join("|")}`,
      at: "the form",
      seen: `${ticks.length === 1 ? "the tick" : `${ticks.length} ticks,`} in ${some([...new Set(ticks.map((f) => `"${cut(fieldName(f), 32)}"`))])}${ticks.length === 1 ? " does" : ", do"} not show in viewers built on Poppler, such as Evince and Okular: they draw this form anew (/NeedAppearances), and it ${seen}`,
      fix,
      rank: 2,
    },
  ];
}

/** An answer whose words such a viewer leaves out as it draws the form anew, and the font it asks for. */
interface Unfonted {
  readonly field: FieldModel;
  readonly answer: string;
  readonly font: string;
}

function unfonted({ doc, model }: PdfRead): Unfonted[] {
  const listed = model.form?.needAppearances === true ? fontsListed(doc) : null;
  if (listed === null) return [];
  return (model.form?.fields ?? []).flatMap((field): Unfonted[] => {
    const font = field.widgets.find((w) => w.visible === "yes")?.look.fontName ?? "";
    const answer = field.kind === "checkbox" || field.kind === "radio" ? "" : answerOf(field);
    return answer === "" || font === "" || listed.has(font) ? [] : [{ field, answer, font }];
  });
}

/** The answers of a form that asks for its fields to be drawn anew, where those viewers find no font for their words in it. */
function wordsLostAnew(was: PdfRead | null, now: PdfRead): Finding[] {
  const keyOf = ({ field, answer }: Unfonted): string => `${field.fullName} ${answer}`;
  const had = new Set(was === null ? [] : unfonted(was).map(keyOf));
  const lost = unfonted(now).filter((u) => !had.has(keyOf(u)));
  if (lost.length === 0) return [];
  const one = lost.length === 1;
  const fonts = some([...new Set(lost.map((u) => `/${u.font}`))]);
  return [
    {
      key: `answers lost anew ${lost.map(keyOf).join("|")}`,
      at: "the form",
      seen: `${one ? "the answer" : `${lost.length} answers,`} in ${some([...new Set(lost.map(({ field }) => `"${cut(fieldName(field), 32)}"`))])}${one ? " does" : ", do"} not show in viewers built on Poppler, such as Evince and Okular: they draw this form anew (/NeedAppearances), and ${fonts}, which ${one ? "its" : "their"} /DA ${one ? "names" : "name"}, is not among its fonts`,
      fix: `Put that font among the form's fonts (/AcroForm /DR /Font) under that name, or name in /DA the one that stood there`,
      rank: 2,
    },
  ];
}

/** The fields of a form drawn anew whose answer those viewers find among no choices, as it is written in other bytes. */
function unlisted({ doc, model }: PdfRead): FieldModel[] {
  if (model.form?.needAppearances !== true) return [];
  return model.form.fields.filter(
    (f) => (f.kind === "combo" || f.kind === "list") && !f.flags.editable && f.widgets.some((w) => w.visible === "yes") && f.value.v === "chosen" && f.value.exports.some((e) => choiceAnew(doc, f.ref, e)),
  );
}
function choicesLostAnew(was: PdfRead | null, now: PdfRead): Finding[] {
  const keyOf = (f: FieldModel): string => `${f.fullName} ${answerOf(f)}`;
  const had = new Set(was === null ? [] : unlisted(was).map(keyOf));
  const lost = unlisted(now).filter((f) => !had.has(keyOf(f)));
  if (lost.length === 0) return [];
  const one = lost.length === 1;
  const plain = lost.every((f) => f.choices.every((o) => o.export === o.shown));
  const drawn = lost.every((f) => showsElse(now.doc, f) === null);
  return [
    {
      key: `choices lost anew ${lost.map(keyOf).join("|")}`,
      at: "the form",
      seen: `${one ? "the answer" : `${lost.length} answers,`} in ${some([...new Set(lost.map((f) => `"${cut(fieldName(f), 32)}"`))])}${one ? " does" : ", do"} not show in viewers built on Poppler, such as Evince and Okular: they draw this form anew (/NeedAppearances) and find ${one ? "it" : "them"} among no choices, as /Opt holds the same words in other bytes`,
      fix: `${drawn ? `Fill ${one ? "it" : "them"} as you did, which writes ${one ? "its look" : "their looks"} (/AP) too` : `Write ${one ? "its look" : "their looks"} (/AP) too`}, and after that set ${one ? "its" : "each"} /V to the choice itself as /Opt holds it${plain ? ` (pypdf: field[NameObject("/V")] = next(o for o in field["/Opt"] if o == answer))` : ""}`,
      rank: 2,
    },
  ];
}

export function lostSigns({ was, now }: PdfLook): Finding[] {
  return [...lostAnew(was, now), ...wordsLostAnew(was, now), ...choicesLostAnew(was, now), ...lostDrawn(was, now)];
}

function lostDrawn(was: PdfRead | null, now: PdfRead): Finding[] {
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
