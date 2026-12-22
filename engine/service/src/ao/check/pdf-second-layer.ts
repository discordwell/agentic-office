// The second layer of a hybrid form (XFA): its own data, which holds each answer again beside the fields. Acrobat and
// Adobe Reader draw the form from it; every other viewer, and most programs that fill a form in, know the fields alone.
import type { FieldModel } from "@agentic-office/contracts";
import { readXfa, xfaSources } from "../../core/pdf/form/index.ts";
import { childElements, localName, tagName, textContent, type XmlTokens } from "../../core/xml/index.ts";
import type { PdfRead } from "./pdf-things.ts";

export interface SecondLayer {
  /** What its data holds for a field, "" for nothing; null where the field's place there is not known. */
  held(f: FieldModel): string | null;
  /** What it shows of itself in a field its data holds nothing for. */
  preset(f: FieldModel): string;
}

const wordsAt = (t: XmlTokens, element: number): string => textContent(t, element).trim();

/** The layer; null for a form with none, or one that cannot be read. */
export function secondLayer({ doc, model }: PdfRead): SecondLayer | null {
  if (model.form === null || model.form.xfa.kind !== "hybrid") return null;
  const sources = xfaSources(doc);
  if (sources === null || !sources.ok || sources.datasets === null) return null;
  const { bindings, template } = readXfa(doc, model.form.fields);
  const [data, form] = [sources.datasets.tokens, sources.template.tokens];
  return {
    held: (f) => {
      const at = bindings.get(f.anchor);
      if (at?.kind !== "bound") return null;
      return at.node === null ? "" : wordsAt(data, at.node);
    },
    preset: (f) => {
      const element = template.get(f.fullName)?.element;
      const value = element === undefined ? undefined : childElements(form, element).find((c) => localName(tagName(form, c)) === "value");
      return value === undefined ? "" : wordsAt(form, value);
    },
  };
}
