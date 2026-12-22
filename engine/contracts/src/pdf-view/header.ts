// The facts header of every PDF read: what decides what any write may do, before content. The pages, which are
// scans, every signature with what it allows and forbids, the form and its second layer, the rest of the document's
// parts, hidden facts and kept objects.
import type { PdfHiddenFact } from "../pdf/model-facts.ts";
import type { PdfFacts } from "../pdf/projection.ts";
import { changedSinceLines, DATA_NOTICE } from "../view/lines.ts";
import { pageItems, pagesWords, plural } from "./words.ts";

function modeText(f: PdfFacts): string {
  if (f.writeMode === "read_only")
    return `read only: ${f.readOnlyWhy ?? "this file cannot be written"}`;
  return f.compacts
    ? "your changes are added as one new revision; one that replaces or removes something, or deletes pages, writes the file again"
    : "your changes are added as one new revision; every earlier byte is kept";
}

export function firstLine(f: PdfFacts): string {
  return `PDF "${f.doc}" · draft ${f.draft} · ${plural(f.pageCount, "page")}, ${f.sizes} · ${modeText(f)}`;
}

function textPart(t: PdfFacts["text"][number]): string {
  const items = pageItems(t.pages);
  switch (t.kind) {
    case "real":
      return `real on ${pagesWords(t.pages)}`;
    case "scanned": {
      const only = items.length === 1 && !items[0]?.includes(" ") ? items[0] : null;
      return only === null || only === undefined
        ? `scans with no text layer: ${items.join(", ")}`
        : `page ${only} is a scan with no text layer`;
    }
    case "ocr_layer":
      return `scans whose only text is an OCR layer, which may be wrong: ${items.join(", ")}`;
    case "mixed":
      return `text over a scan: ${items.join(", ")}`;
    case "none":
      return `no text: ${items.join(", ")}`;
    case "blank":
      return `blank: ${items.join(", ")}`;
  }
}

function signatureLines(f: PdfFacts): string[] {
  const form = f.form === null ? " · form: none" : "";
  if (f.signatures.length === 0) return [`signatures: none · every operation allowed${form}`];
  const list = (xs: readonly string[]): string => (xs.length === 0 ? "nothing" : xs.join(", "));
  const lines = f.signatures.flatMap((s, i) => [
    `${i === 0 ? "signatures: " : "  and: "}${s.line}`,
    `  allows: ${list(s.allows)} · forbids: ${list(s.forbids)} · a redacted copy would be unsigned`,
  ]);
  return f.form === null ? [...lines, "form: none"] : lines;
}

function formLines(f: PdfFacts): string[] {
  const form = f.form;
  if (form === null) return [];
  const { here, script } = form.calculated;
  const by = [
    ...(here > 0 ? [`${here} by the tools`] : []),
    ...(script > 0 ? [`${script} by a script not run here`] : []),
  ];
  const parts = [
    `${plural(form.fields, "field")} (${form.byKind})`,
    form.requiredEmpty === 0
      ? "no required field empty"
      : `${form.requiredEmpty} required and empty`,
    ...(by.length === 0 ? [] : [`${here + script} calculated: ${by.join(", ")}`]),
  ];
  const layer = form.secondLayer;
  const second =
    layer === "none"
      ? []
      : layer === "dynamic"
        ? [
            "  second layer: dynamic XFA, whose fields live only there, so the form is read only here",
          ]
        : [
            `  second layer: XFA data, ${layer.bound} of ${layer.of} fillable fields bound, kept in step with each fill`,
          ];
  return [`form: ${parts.join(" · ")}`, ...second];
}

/** One hidden fact as the header prints it; scripts and earlier revisions are counted in the `also` line. */
export function hiddenText(h: PdfHiddenFact): string | null {
  switch (h.fact) {
    case "hidden_field":
      return `hidden field {${h.field}}`;
    case "invisible_text":
      return `invisible text on page ${h.page}, ${plural(h.chars, "character")}`;
    case "white_text":
      return `white text on page ${h.page}, ${plural(h.chars, "character")}`;
    case "text_outside_crop":
      return `text outside the page's edges on page ${h.page}, ${plural(h.chars, "character")}`;
    case "covered_text":
      return `text covered by a box or image on page ${h.page}, ${plural(h.chars, "character")}, still in the file`;
    case "hidden_note":
      return `hidden note {${h.note}}`;
    case "layer_off":
      return `layer "${h.layer}" is off${h.on
        .map((p) => `, ${plural(p.chars, "character")} on page ${p.page}`)
        .join("")}${h.on.length === 0 ? "" : ", none among the pages' words"}`;
    case "script":
    case "earlier_revisions":
      return null;
  }
}

const PAGE_FACTS: {
  readonly [K in "invisible_text" | "white_text" | "text_outside_crop" | "covered_text"]: string;
} = {
  invisible_text: "invisible text",
  white_text: "white text",
  text_outside_crop: "text outside the page's edges",
  covered_text: "text covered by a box or image, still in the file,",
};
/** At most this many hidden fields or notes are named one by one; the rest are counted (inferred). */
const NAMED = 12;

/**
 * The hidden line's parts, one per kind, so a long document's header stays short: "white text on page 14, 38
 * characters", "white text on pages 2 to 9 and 14, 410 characters", "hidden fields {a}, {b} and 3 more".
 */
function hiddenParts(hidden: readonly PdfHiddenFact[]): string[] {
  const out: string[] = [];
  for (const kind of Object.keys(PAGE_FACTS) as (keyof typeof PAGE_FACTS)[]) {
    const facts = hidden.filter(
      (h): h is Extract<PdfHiddenFact, { fact: typeof kind }> => h.fact === kind,
    );
    if (facts.length === 1) out.push(hiddenText(facts[0] as PdfHiddenFact) ?? "");
    if (facts.length > 1) {
      const pages = facts.map((h) => h.page).sort((a, b) => a - b);
      const chars = facts.reduce((n, h) => n + h.chars, 0);
      out.push(`${PAGE_FACTS[kind]} on ${pagesWords(spans(pages))}, ${plural(chars, "character")}`);
    }
  }
  const anchors = hidden.flatMap((h) => (h.fact === "hidden_field" ? [`{${h.field}}`] : []));
  const notes = hidden.flatMap((h) => (h.fact === "hidden_note" ? [`{${h.note}}`] : []));
  const named = (what: string, xs: readonly string[]): string =>
    `${what} ${xs.slice(0, NAMED).join(", ")}${xs.length > NAMED ? ` and ${xs.length - NAMED} more` : ""}`;
  if (anchors.length > 0)
    out.push(named(anchors.length === 1 ? "hidden field" : "hidden fields", anchors));
  if (notes.length > 0) out.push(named(notes.length === 1 ? "hidden note" : "hidden notes", notes));
  for (const h of hidden) if (h.fact === "layer_off") out.push(hiddenText(h) ?? "");
  return out;
}

/** Sorted page numbers as "1-3,5". */
function spans(pages: readonly number[]): string {
  const out: string[] = [];
  for (let i = 0; i < pages.length;) {
    let j = i;
    while (j + 1 < pages.length && pages[j + 1] === (pages[j] ?? 0) + 1) j++;
    out.push(i === j ? String(pages[i]) : `${pages[i]}-${pages[j]}`);
    i = j + 1;
  }
  return out.join(",");
}

/** The header lines of a read: the first line, the data notice, a person's changes, then the facts. */
export function factsLines(f: PdfFacts): string[] {
  const hidden = hiddenParts(f.hidden);
  return [
    firstLine(f),
    DATA_NOTICE,
    ...changedSinceLines(f.changedSinceBase),
    `text: ${f.text.map(textPart).join(" · ")}`,
    ...signatureLines(f),
    ...formLines(f),
    `also: ${f.also.join(" · ")}`,
    ...(hidden.length === 0 ? [] : [`hidden: ${hidden.join(" · ")}`]),
    ...(f.kept.length === 0 ? [] : [`kept as is: ${f.kept.join(" · ")}`]),
  ];
}
