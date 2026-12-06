// The form view: one line per field, anchor, label, kind, facts, choices and value in that order. fb names a field
// by its printed label under its section; plain by its full name and place on the page, with button states in place
// of the words printed by each button.
import type { FieldLine, FormView, PdfViewSwitches } from "../pdf/projection.ts";
import { at, choiceText, choiceWord, plural } from "./words.ts";

const CHOICE_KIND = /^(one|several) of \((.+)\)$/u;

function choicesText(f: FieldLine, arm: PdfViewSwitches, what: string): string {
  if (what === "buttons")
    return (arm.view === "plain" ? f.states : f.choices.map((c) => choiceWord(c.shown))).join(", ");
  return f.choices.map((c) => choiceText(c.shown, c.export)).join(", ");
}

/** "one of: Owner, Tenant, Agent (buttons)", or the kind as it is. */
export function kindText(f: FieldLine, arm: PdfViewSwitches): string {
  const m = CHOICE_KIND.exec(f.kind);
  if (m === null) return f.kind;
  return `${m[1] ?? "one"} of: ${choicesText(f, arm, m[2] ?? "")} (${m[2] ?? ""})`;
}

const SOURCE_NOTE: Partial<Record<FieldLine["label"]["source"], string>> = {
  tooltip: "label from the field's tooltip",
  below: "label printed below the line",
  name: "label from the field's name",
};

const unsure = (f: FieldLine): boolean =>
  !f.label.sure || f.label.source === "name" || f.label.text === null;

/**
 * What fb says after a field's value about where its label came from. A label that is not sure says so, and the form
 * view says once a page that the anchor, not the label, names the field.
 */
function labelNotes(f: FieldLine): string[] {
  const l = f.label;
  const note = SOURCE_NOTE[l.source];
  return [
    ...(unsure(f) ? ["label uncertain"] : []),
    ...(l.alsoTooltip === null ? [] : [`tooltip: "${l.alsoTooltip}"`]),
    ...(l.hint === null ? [] : [`printed in the box: "${l.hint}"`]),
    ...(note === undefined ? [] : [note]),
  ];
}

/** One field as a line of the form view, a find hit, or a refusal names it, without indent. */
export function fieldText(f: FieldLine, arm: PdfViewSwitches): string {
  const signs = f.kind === "signature" ? ["only a person signs"] : [];
  if (arm.view === "plain")
    return [
      `{${f.anchor}} ${f.fullName}`,
      kindText(f, arm),
      ...(f.rect === null ? [] : [`at ${at(f.rect)}`]),
      ...f.facts,
      f.shown,
      ...signs,
    ].join(" · ");
  const name = f.label.text === null ? f.fullName : `"${f.label.text}"`;
  return [
    `{${f.anchor}} ${name}`,
    kindText(f, arm),
    ...f.facts,
    f.shown,
    ...signs,
    ...labelNotes(f),
  ].join(" · ");
}

/** The FORM section's first line. `of`: the form's fields; `here`: the pages a pages read names, else null. */
export function formHead(of: number, here: string | null, arm: PdfViewSwitches): string {
  const fields = here === null ? plural(of, "field") : `${plural(of, "field")} on ${here}`;
  return arm.view === "plain"
    ? `FORM · ${fields} by page and position · each named by its full name`
    : `FORM · ${fields} in reading order · each label is the text printed by the field unless marked`;
}

/**
 * The sections and their field lines; plain prints a page alone where fb prints its section. In fb a page's last
 * section is followed by one line for its uncertain labels, worded so that a model keeps trusting a right one.
 */
export function sectionLines(form: FormView, arm: PdfViewSwitches): string[] {
  return form.sections.flatMap((s, i) => {
    const lastOfPage = form.sections[i + 1]?.page !== s.page;
    const doubted =
      arm.view === "plain" || !lastOfPage
        ? []
        : form.sections
            .filter((x) => x.page === s.page)
            .flatMap((x) => x.fields.filter(unsure).map((f) => f.anchor));
    return [
      arm.view === "plain" || s.title === null ? `page ${s.page}` : `page ${s.page} · ${s.title}`,
      ...s.fields.map((f) => `  ${fieldText(f, arm)}`),
      ...(doubted.length === 0
        ? []
        : [
            `  labels marked uncertain on page ${s.page}: each anchor is exact, and a fill by anchor never depends on its label`,
          ]),
    ];
  });
}
