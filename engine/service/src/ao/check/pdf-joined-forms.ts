// Filled forms joined into one PDF, as programs that only put pages behind each other leave them. Under the names the
// fields had in each, three people's answers are "name": by the format (ISO 32000-1, 12.7.3.2) fields of one full name
// are one field with one value, so a program that reads the form finds one person's answers for all (pypdf's append).
// Or the form lists the first file's fields alone, and nothing reads the others' (poppler's pdfunite).
import { dictOf } from "../../core/pdf/objects/index.ts";
import { annotsOf } from "../../core/pdf/pages/page.ts";
import { at, isWidget, pageTree, resolve, textString, type PdfModel } from "../../core/pdf/read/index.ts";
import { answerOf, fieldName, pageName, type PdfRead } from "./pdf-things.ts";
import { cut, some, type Finding } from "./things.ts";

type Field = NonNullable<PdfModel["form"]>["fields"][number];

const MEND = `Join the forms anew, each with a name of its own before its fields' (pypdf: r = PdfReader(path); r.add_form_topname("form2"); writer.append(r))`;

/** The fields of each name that stand in the form more than once and do not all answer the same. */
const twins = (model: PdfModel): Map<string, Field[]> =>
  new Map([...Map.groupBy(model.form?.fields ?? [], (f) => f.fullName)].filter(([, all]) => new Set(all.map(answerOf)).size > 1));

function twinFields(was: PdfRead | null, { model }: PdfRead): Finding[] {
  const had = was === null ? new Map<string, Field[]>() : twins(was.model);
  const found = [...twins(model)].filter(([name]) => !had.has(name));
  const answered = found.map(([, all]) => [...new Map(all.filter((f) => answerOf(f) !== "").map((f) => [answerOf(f), f] as const)).values()]);
  const [first, second] = answered.find((all) => all.length > 1) ?? [];
  if (first === undefined || second === undefined) return [];
  const on = (f: Field): string => {
    const page = model.pages.find((p) => p.key === f.widgets[0]?.page);
    return `"${cut(answerOf(f), 32)}"${page === undefined ? "" : ` on ${pageName(model, page)}`}`;
  };
  return [{
    key: `joined forms ${found.map(([name]) => name).join("|")}`,
    at: "the form",
    seen: `${found.length === 1 ? "a field stands" : `${found.length} fields stand`} in it more than once under one name with different answers, as joined forms do: "${cut(fieldName(first), 32)}" is ${on(first)} and ${on(second)}. Fields of one name are one field, so a program that reads the form finds one of the answers for all`,
    fix: MEND,
    rank: 1,
  }];
}

interface Stray {
  readonly answer: string;
  readonly page: string;
}
/** The answers in boxes that stand on a page and in no form, where the file has one. */
function strays({ doc, model }: PdfRead): Stray[] {
  const fields = model.form?.fields ?? [];
  if (fields.length === 0) return [];
  const listed = new Set(fields.flatMap((f) => [f.ref, ...f.widgets.map((w) => w.ref)]).map((r) => `${r}`));
  const pages = new Map(model.pages.map((p) => [p.ref, p] as const));
  return pageTree(doc).flatMap((node) => {
    const page = pages.get(node.ref);
    return annotsOf(doc, node).flatMap((entry): Stray[] => {
      const box = resolve(doc, entry);
      const dict = dictOf(box);
      if (page === undefined || entry.t !== "ref" || dict === null || !isWidget(dict)) return [];
      const held = at(doc, box, "V") ?? at(doc, at(doc, box, "Parent"), "V");
      const answer = held?.t === "str" ? textString(held.v).trim() : "";
      return answer === "" || listed.has(`${entry.v}`) ? [] : [{ answer, page: pageName(model, page) }];
    });
  });
}

function strayAnswers(was: PdfRead | null, now: PdfRead): Finding[] {
  const found = strays(now);
  if (found.length === 0 || (was !== null && strays(was).length > 0)) return [];
  const pages = [...new Set(found.map((s) => s.page))];
  return [{
    key: `joined forms unlisted ${found.map((s) => s.answer).join("|")}`,
    at: "the form",
    seen: `${found.length === 1 ? "an answer stands" : `${found.length} answers stand`} in boxes that the file's form does not list (${some(found.map((s) => `"${cut(s.answer, 32)}"`))}, on ${some(pages)}), as joined forms do where the first one's fields alone are listed: a program that reads the form does not find ${found.length === 1 ? "it" : "them"}`,
    fix: MEND,
    rank: 1,
  }];
}

export const joinedForms = ({ was, now }: { readonly was: PdfRead | null; readonly now: PdfRead }): Finding[] => [...twinFields(was, now), ...strayAnswers(was, now)];
