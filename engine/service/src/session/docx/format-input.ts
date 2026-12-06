// doc.format's items as the core's format operations: each action takes its own fields, and an item that lacks what
// its action needs, or carries a field another action takes, is invalid_input naming that field.
import type { FormatItem, RefusalReason } from "@agentic-office/contracts";
import type { AnchorId, DocOp, SetParagraph } from "@agentic-office/types";

type Field = keyof FormatItem;
const MARKS = ["bold", "italic", "underline", "strike", "script"] as const;
const SPACING = [
  "spaceBefore",
  "spaceAfter",
  "lineSpacing",
  "keepWithNext",
  "align",
  "border",
  "borderColor",
  "shade",
] as const;
/** A style's face, which only a format of the style takes: `bold` and `italic` here are the style's, not a run's. */
const FACE = ["font", "size", "color", "bold", "italic"] as const;
const TAKES: { readonly [K in FormatItem["action"]]: readonly Field[] } = {
  style: ["style", "clear"],
  list: ["like", "level", "remove", "kind"],
  run: ["expect", "occurrence", "exact", ...MARKS, "characterStyle", "clear"],
  paragraph: [...SPACING, "toStyle", ...FACE],
  table: ["tableStyle", "borders", "breakAcrossPages"],
};
const OPTIONAL: readonly Field[] = [
  "style",
  "clear",
  "like",
  "level",
  "remove",
  "kind",
  "expect",
  "occurrence",
  "exact",
  ...MARKS,
  "characterStyle",
  ...SPACING,
  "toStyle",
  ...FACE,
  "tableStyle",
  "borders",
  "breakAcrossPages",
];

const issue = (k: number, field: string, problem: string, expected: string): RefusalReason => ({
  code: "invalid_input",
  issues: [{ path: `formats[${k}].${field}`, problem, expected, didYouMean: null }],
});

/** What the item lacks or carries beyond its action, or null. */
export function formatIssue(f: FormatItem, k: number): RefusalReason | null {
  const extra = OPTIONAL.find((x) => f[x] !== undefined && !TAKES[f.action].includes(x));
  if (extra !== undefined)
    return issue(
      k,
      extra,
      `${f.action} takes no ${extra}`,
      `${f.action} with ${TAKES[f.action].join(", ")}`,
    );
  if (f.action === "style" && (f.style === undefined || f.style.trim() === ""))
    return issue(k, "style", "style is missing or empty", "the name of a paragraph style");
  if (f.action === "list") return listIssue(f, k);
  if (f.action === "paragraph" && [...SPACING, ...FACE].every((m) => f[m] === undefined))
    return issue(k, "spaceAfter", "no spacing named", `one of ${SPACING.join(", ")}`);
  const face = FACE.find((m) => f[m] !== undefined);
  if (f.action === "paragraph" && face !== undefined && f.toStyle !== true)
    return issue(
      k,
      face,
      `${face} without toStyle`,
      `toStyle: true, so the style takes the ${face}`,
    );
  if (
    f.action === "table" &&
    [f.tableStyle, f.borders, f.breakAcrossPages].every((x) => x === undefined)
  )
    return issue(k, "tableStyle", "no table look named", "tableStyle, borders, breakAcrossPages");
  if (
    f.action === "run" &&
    MARKS.every((m) => f[m] === undefined) &&
    f.characterStyle === undefined &&
    f.clear !== true
  )
    return issue(
      k,
      "bold",
      "no formatting named",
      `one of ${[...MARKS, "characterStyle", "clear"].join(", ")}`,
    );
  return null;
}

/** What a list item's fields contradict or lack, or null. */
function listIssue(f: FormatItem, k: number): RefusalReason | null {
  const list = [f.like, f.level, f.kind];
  if (f.remove === true && list.some((x) => x !== undefined))
    return issue(k, "remove", "remove with like, level or kind", "remove alone, or like and level");
  if (f.like !== undefined && f.kind !== undefined)
    return issue(k, "kind", "kind with like", "kind for a new list, or like to join a list");
  if (f.remove !== true && list.every((x) => x === undefined))
    return issue(k, "like", "nothing to change", "like, level, kind, or remove");
  return null;
}

/** The operation an item asks for; `a` checks an anchor's grammar and throws a refusal on a malformed one. */
export function formatOp(a: (text: string) => AnchorId, f: FormatItem): DocOp {
  const anchor = a(f.anchor);
  switch (f.action) {
    case "style":
      return {
        op: "set_style",
        anchor,
        style: (f.style ?? "").trim(),
        ...(f.clear === undefined ? {} : { clear: f.clear }),
      };
    case "list":
      return {
        op: "set_list",
        anchor,
        ...(f.like === undefined ? {} : { like: a(f.like) }),
        ...(f.level === undefined ? {} : { level: f.level }),
        ...(f.remove === undefined ? {} : { remove: f.remove }),
        ...(f.kind === undefined ? {} : { kind: f.kind }),
      };
    case "run":
      return runOp(anchor, f);
    case "paragraph":
      return paragraphOp(anchor, f);
    case "table":
      return tableOp(anchor, f);
  }
}

/** A run item as format_runs: the fields it names, and no others. */
function runOp(anchor: AnchorId, f: FormatItem): DocOp {
  return {
    op: "format_runs",
    anchor,
    ...(f.expect === undefined ? {} : { expect: f.expect }),
    ...(f.occurrence === undefined ? {} : { occurrence: f.occurrence }),
    ...(f.exact === undefined ? {} : { exact: f.exact }),
    ...(f.bold === undefined ? {} : { bold: f.bold }),
    ...(f.italic === undefined ? {} : { italic: f.italic }),
    ...(f.underline === undefined ? {} : { underline: f.underline }),
    ...(f.strike === undefined ? {} : { strike: f.strike }),
    ...(f.script === undefined ? {} : { script: f.script }),
    ...(f.characterStyle === undefined ? {} : { characterStyle: f.characterStyle }),
    ...(f.clear === undefined ? {} : { clear: f.clear }),
  };
}

/** A table item as set_table. */
function tableOp(anchor: AnchorId, f: FormatItem): DocOp {
  return {
    op: "set_table",
    anchor,
    ...(f.tableStyle === undefined ? {} : { tableStyle: f.tableStyle.trim() }),
    ...(f.borders === undefined ? {} : { borders: f.borders }),
    ...(f.breakAcrossPages === undefined ? {} : { breakAcrossPages: f.breakAcrossPages }),
  };
}

/** A paragraph item as set_paragraph: the fields it names, and no others. */
function paragraphOp(anchor: AnchorId, f: FormatItem): SetParagraph {
  const op: { -readonly [K in keyof SetParagraph]: SetParagraph[K] } = {
    op: "set_paragraph",
    anchor,
  };
  if (f.spaceBefore !== undefined) op.spaceBefore = f.spaceBefore;
  if (f.spaceAfter !== undefined) op.spaceAfter = f.spaceAfter;
  if (f.lineSpacing !== undefined) op.lineSpacing = f.lineSpacing;
  if (f.keepWithNext !== undefined) op.keepWithNext = f.keepWithNext;
  if (f.align !== undefined) op.align = f.align;
  if (f.toStyle !== undefined) op.toStyle = f.toStyle;
  if (f.font !== undefined) op.font = f.font.trim();
  if (f.size !== undefined) op.size = f.size;
  if (f.color !== undefined) op.color = f.color.toUpperCase();
  if (f.bold !== undefined) op.bold = f.bold;
  if (f.italic !== undefined) op.italic = f.italic;
  if (f.border !== undefined) op.border = f.border;
  if (f.borderColor !== undefined) op.borderColor = f.borderColor.toUpperCase();
  if (f.shade !== undefined) op.shade = f.shade === "none" ? "none" : f.shade.toUpperCase();
  return op;
}
