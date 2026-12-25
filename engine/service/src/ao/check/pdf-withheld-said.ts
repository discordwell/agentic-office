// Words that the work took out from under a black box, or put one over, and that the file still says openly elsewhere: a
// bookmark that names the witness whose name its page hides, another page, the file's own title or keywords, a note, a
// form's answer, a link's address or the name of an attached file. Whoever gets the file reads them there.
import { xmpOf, type PageModel } from "../../core/pdf/read/index.ts";
import type { Lost } from "./pdf-taken-along.ts";
import { answerOf, fieldName, linksOf, marksOf, pageName, shownOf, type PdfRead } from "./pdf-things.ts";
import { cut, listed, some, type Finding } from "./things.ts";

const plain = (t: string): string => t.replace(/[^\p{L}\p{N}]+/gu, "").toLowerCase();
/** Whether words tell one thing from all others: a name of two words, a number of six figures or more. */
const telling = (t: string): boolean => /\p{Lu}[\p{L}'’.-]+(?:\s+\p{Lu}[\p{L}'’.-]*)+/u.test(t) || (t.match(/\d/gu) ?? []).length >= 6;
/** The most words of a run that is looked for: a longer one is a sentence, which stands once. */
const LONG = 6;

/** A place that may say them, and the call that takes them out there, where it is not plain. */
interface Said {
  readonly at: string;
  readonly text: string;
  readonly call?: string;
}

/** Where a file says something, but for its pages: what a viewer shows beside them. */
function besidePages(now: PdfRead): Said[] {
  const { model } = now;
  const { title, subject, author, keywords } = model.meta;
  const properties = Object.entries({ title, subject, author, keywords }).flatMap(([name, text]): Said[] =>
    text === null ? [] : [{ at: `in the file's ${name}`, text, call: `\`doc.set_metadata({**doc.metadata, "${name}": "…"})\`` }],
  );
  const pages = new Map(model.pages.map((p) => [p.key, pageName(model, p)] as const));
  return [
    ...marksOf(now).map((m) => ({ at: `in the bookmark "${cut(m.title, 48)}"`, text: m.title, call: "`toc = doc.get_toc(False)`, change the title, `doc.set_toc(toc)`" })),
    ...properties,
    // The second list of them that a file may carry, which `set_metadata` leaves as it is.
    { at: "in the file's XMP metadata", text: xmpOf(now.doc).replace(/<[^>]*>/gu, " "), call: "`doc.del_xml_metadata()`" },
    ...model.notes.map((n) => ({ at: `in a note on ${pages.get(n.page) ?? "a page"}`, text: `${n.text ?? ""} ${n.author ?? ""}` })),
    ...(model.form?.fields ?? []).map((f) => ({ at: `in the form's "${cut(fieldName(f), 48)}"`, text: answerOf(f) })),
    ...linksOf(now).flatMap((l) => (l.to === null ? [{ at: `in a link's address on ${pageName(model, l.on)}`, text: l.words }] : [])),
    ...model.attachments.map((a) => ({ at: `in the name of the attached file "${cut(a.name, 48)}"`, text: a.name })),
  ];
}

export function withheldSaid(now: PdfRead, lost: ReadonlyMap<PageModel, Lost>): Finding[] {
  const taken = new Map([...lost].flatMap(([n, l]) => l.taken.filter((t) => telling(t) && t.split(" ").length <= LONG).map((t) => [plain(t), { words: t, on: n }] as const)));
  if (taken.size === 0) return [];
  const beside = besidePages(now).map((s) => ({ ...s, text: plain(s.text) }));
  const pages = now.model.pages.map((p): Said => ({ at: `on ${pageName(now.model, p)}`, text: plain(p.lines.map(shownOf).join(" ")) }));
  return [...taken].flatMap(([key, { words, on }]): Finding[] => {
    const says = [...beside, ...pages].filter((p) => p.text.includes(key));
    if (says.length === 0) return [];
    const calls = [...new Set(says.flatMap((s) => s.call ?? []))];
    const isShown = says.every((s) => /^(?:in the bookmark|on page)/u.test(s.at));
    return [
      {
        key: `withheld said ${words}`,
        at: pageName(now.model, on),
        seen: `"${cut(words)}" was taken out from under the black box there, and still stands ${some(says.map((s) => s.at))}, where ${isShown ? "everybody" : "anybody"} ${isShown ? "reads" : "can read"} it`,
        fix: `Take it out there too${calls.length === 0 ? "" : ` (PyMuPDF: ${listed(calls)})`}, or say in your reply that it stands there`,
        rank: 1,
      },
    ];
  });
}
