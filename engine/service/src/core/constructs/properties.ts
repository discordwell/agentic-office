// set_properties resolved: each property the op names whose text differs from the file's, with the text it has now.
// A property whose part the file lacks has "" and the write makes the part, as Word writes both parts in every file
// it saves; one whose part does not read is refused. The languages are the styles part's (styles/language.ts): their
// change is a definition the batch writes with the others, and a format change of each run that carried an old one;
// the languages taken off styles and runs likewise (marked.ts), with a note of what was taken off and what is left. The
// protection is the settings part's (wml/protection.ts), refused where a password holds it.
import type { ReceiptNote } from "@agentic-office/contracts";
import type { EditingLeft, OpId, SetProperties } from "@agentic-office/types";
import { FILE_PROPERTIES, fileProperties, propertyPart, type FileProperty } from "../opc/index.ts";
import { found, refuse, type Context, type Found } from "../ops/targets.ts";
import type { Relanguage } from "../styles/define.ts";
import { protectionOf } from "../wml/index.ts";
import { slotsOf, stylesPart, type LanguageSlot, type Unmark } from "../styles/language.ts";
import {
  languageUse,
  markOutcome,
  shownOf,
  withChanges,
  type LanguageUse,
  type MarkPlace,
} from "./marked.ts";
import { issue } from "./words.ts";

export interface PropertiesPlan {
  readonly k: "properties";
  readonly index: number;
  readonly op: OpId;
  readonly notes: readonly ReceiptNote[];
  readonly set: readonly {
    readonly name: FileProperty;
    readonly before: string;
    readonly after: string;
  }[];
  /** The language's change, written with the batch's definitions. */
  readonly defines?: readonly Relanguage[];
  /** What Restrict Editing leaves a person, now and after. */
  readonly editing?: { readonly before: EditingLeft; readonly after: EditingLeft };
}

type LanguagesNote = Extract<ReceiptNote, { note: "languages_marked" }>;

/** The marks taken off by place, as a change of language takes them (styles/language.ts Unmark). */
function unmarkOf(op: SetProperties, use: LanguageUse): Unmark | undefined {
  if (op.unmark === undefined || op.unmark.length === 0) return undefined;
  const tags = (from: MarkPlace): Set<string> =>
    new Set((op.unmark ?? []).flatMap((m) => (m.from === from ? [m.language] : [])));
  return { slots: use.slots, defaults: use.defaults, styles: tags("styles"), runs: tags("runs") };
}

/**
 * The receipt's note of a change of language: what it takes off, the other languages it leaves, and in a tracked save
 * that the default and the styles were written directly, as Word tracks no change of them; null when it has none of
 * these to say, so a file Word will still check in another language is never said to be set to the new one.
 */
function languagesNote(
  c: Context,
  use: LanguageUse,
  edit: Relanguage,
  tracked: boolean,
): LanguagesNote | null {
  const { off, left, remarked } = markOutcome(c.state.doc, use, edit, c.stamp);
  const untracked = tracked && (edit.changes.length > 0 || off.some((m) => m.styles > 0));
  const said = remarked.styles + remarked.runs + remarked.marks > 0;
  if (off.length === 0 && (edit.changes.length === 0 || left.length === 0) && !untracked && !said)
    return null;
  const from = edit.changes.flatMap((x) => (x.from === "" ? [] : [x.from])).join(", ");
  return {
    note: "languages_marked",
    language: shownOf(withChanges(use.defaults, edit.changes), use.slots),
    off: [...off],
    left: [...left],
    ...(said ? { from, remarked } : {}),
    ...(untracked ? { untracked: true as const } : {}),
  };
}

/**
 * The languages' change, each tag to the slot of its kind, and the languages it takes off styles and runs, with the
 * receipt's note of it; or the problem that refuses it; null when the op names none or the file has each and no
 * mark of what it takes off.
 */
function languageChange(
  c: Context,
  op: SetProperties,
  index: number,
  tracked: boolean,
): Found<{ readonly define: Relanguage; readonly note: LanguagesNote | null }> | null {
  if (op.language === undefined && op.unmark === undefined) return null;
  const at = `ops[${index}].language`;
  const use = languageUse(c.state.doc);
  if (use === undefined || stylesPart(c.state.doc) === null)
    return refuse(
      issue(
        at,
        "this file's styles part is missing or does not read as XML",
        "a file saved by Word, which writes one that does",
      ),
    );
  const after =
    op.language === undefined ? new Map<LanguageSlot, string>() : slotsOf(op.language);
  if (typeof after === "string")
    return refuse(issue(at, after, "one Latin, one East Asian and one complex-script language"));
  const before = use.defaults;
  const changes = [...after]
    .filter(([slot, to]) => before[slot] !== to)
    .map(([slot, to]) => ({ slot, from: before[slot], to }));
  const unmark = unmarkOf(op, use);
  const define: Relanguage = {
    k: "language",
    changes,
    ...(unmark === undefined ? {} : { unmark }),
  };
  const note = languagesNote(c, use, define, tracked);
  const takes = note !== null && note.off.length > 0;
  return changes.length === 0 && !takes ? null : found({ define, note });
}

/** The protection's change; null where the file has it so already, and a refusal where a password holds it. */
function editingChange(
  c: Context,
  op: SetProperties,
  index: number,
): Found<NonNullable<PropertiesPlan["editing"]>> | null {
  if (op.editing === undefined) return null;
  const now = protectionOf(c.state.doc);
  const before = now?.kind ?? "none";
  if (before === op.editing) return null;
  return now?.password === true
    ? refuse(
        issue(
          `ops[${index}].editing`,
          "a password keeps this file's protection on",
          "the protection as it is: whoever has the password stops it in Word (Review, Restrict Editing, Stop Protection)",
        ),
      )
    : found({ before, after: op.editing });
}

export function resolveProperties(
  c: Context,
  op: SetProperties,
  index: number,
  id: OpId,
  tracked: boolean,
): Found<PropertiesPlan> {
  const now = fileProperties(c.state.doc);
  const set: PropertiesPlan["set"][number][] = [];
  for (const name of FILE_PROPERTIES) {
    const after = op[name];
    if (after === undefined) continue;
    const before = now[name];
    if (before === undefined)
      return refuse(
        issue(
          `ops[${index}].${name}`,
          `this file's ${propertyPart(c.state.doc, name)} does not read as XML`,
          "a file saved by Word, which writes one that does",
        ),
      );
    if (before !== after) set.push({ name, before, after });
  }
  const language = languageChange(c, op, index, tracked);
  if (language !== null && !language.ok) return refuse(language.reason);
  const editing = editingChange(c, op, index);
  if (editing !== null && !editing.ok) return refuse(editing.reason);
  if (set.length === 0 && language === null && editing === null)
    return refuse({ code: "no_change", index, why: "same_text" });
  const defines = language === null ? {} : { defines: [language.value.define] };
  const notes = language?.value.note == null ? [] : [language.value.note];
  const protects = editing === null ? {} : { editing: editing.value };
  return found({ k: "properties", index, op: id, notes, set, ...defines, ...protects });
}
