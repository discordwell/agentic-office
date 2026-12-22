// styles.md's last line as a save reads it: the file's properties it changed become one set_properties; the
// document's language, the languages taken off the styles and runs its also marked item named, and Word's Restrict
// Editing turned on or off, another, which a save writes in a batch of its own (plan/cut.ts). The line taken out is written again, with a note; any other change of
// it is refused.
import type { FolderChange, FolderNote, FolderProblem } from "@agentic-office/contracts/folder";
import {
  LANGUAGE_TAGS,
  type AnchorId,
  type LanguageMark,
  type SetProperties,
} from "@agentic-office/types";
import type { MarkPlace } from "../../../core/constructs/index.ts";
import { FILE_PROPERTIES, slotsOf } from "../../../core/index.ts";
import { EDITING, readEditing } from "../render/protection.ts";
import { isPropertiesLine, readProperties, SHOWN_PROPERTIES, WORDS } from "../render/properties.ts";
import { takenOutAt } from "./own-lines.ts";
import { problem, readOnly } from "./problems.ts";

type FormatChange = Extract<FolderChange, { c: "format" }>;

const PROPS_SAID =
  "styles.md's last line sets the file's properties: write the new words between the quotes, and keep the rest of the line.";
const LANGUAGE_SAID =
  'A language is a tag such as "en-US" or "ja-JP": a language, then a region, as Word names them. Word keeps one for Latin, one for East Asian and one for complex-script text: name at most one of each, comma-separated.';

export const EDITING_SAID: string = `restrict editing says what a person may still do in the file in Word, on styles.md's last line: write ${WORDS.editing} "${EDITING.forms}", or in its quotes one of ${Object.values(EDITING)
  .map((w) => `"${w}"`)
  .join(", ")}. ao sets no password: one is set in Word (Review, Restrict Editing).`;
const HELD_SAID =
  "A password keeps this protection on, and a save neither takes it off nor changes it: whoever has the password stops it in Word (Review, Restrict Editing, Stop Protection). Leave the item as it was; body.md's edits are saved all the same.";

/** The refusal of an also marked text a save cannot take, naming the marks this file has: `was`, as the line showed them. */
const markedSaid = (was: string | undefined): string =>
  was === undefined
    ? "also marked names the languages the file's styles and runs are marked with besides the document's, and this file has none: take the item out of the line, or empty its quotes."
    : `also marked names the languages the file's styles and runs are marked with besides the document's, in this file "${was}": to set those to the document's language, take a language, or its styles or its runs, out of the quotes, or empty them; keep the rest as it was.`;

/** The marks an also marked text names: each language with its count of styles and of runs; null for another text. */
function marksOf(text: string): Map<string, Partial<Record<MarkPlace, number>>> | null {
  const out = new Map<string, Partial<Record<MarkPlace, number>>>();
  if (text.trim() === "") return out;
  let at = 0;
  for (const m of text.matchAll(/([^\s,()"]+) \(([^)]*)\)(?:, |$)/gu)) {
    if (m.index !== at || out.has(m[1] ?? "")) return null;
    const counts: Partial<Record<MarkPlace, number>> = {};
    for (const part of (m[2] ?? "").split(", ")) {
      const c = /^(\d+) (style|run)s?$/u.exec(part);
      const place = c?.[2] === "style" ? "styles" : "runs";
      if (c === null || counts[place] !== undefined) return null;
      counts[place] = Number(c[1]);
    }
    out.set(m[1] ?? "", counts);
    at += m[0].length;
  }
  return at === text.length ? out : null;
}

/**
 * The marks a properties line's also marked text takes off: each language and place it showed that the new text
 * leaves out, all of them when the item is gone, none from a line that showed none; null when the new text names a
 * mark it did not show, or another count, which a save cannot write.
 */
function unmarked(was: string | undefined, now: string | undefined): LanguageMark[] | null {
  const before = was === undefined ? new Map() : marksOf(was);
  const after = now === undefined ? new Map() : marksOf(now);
  if (before === null || after === null) return null;
  for (const [tag, counts] of after)
    for (const place of ["styles", "runs"] as const)
      if (counts[place] !== undefined && counts[place] !== before.get(tag)?.[place]) return null;
  return [...before].flatMap(([tag, counts]) =>
    (["styles", "runs"] as const).flatMap((from) =>
      counts[from] !== undefined && after.get(tag)?.[from] === undefined
        ? [{ language: tag, from }]
        : [],
    ),
  );
}

/**
 * The languages a properties line's new text names, where they differ from those it showed: undefined for none, null
 * for a text a save cannot take (not tags, or two of one kind).
 */
function newLanguages(was: string | undefined, now: string | undefined): string | null | undefined {
  if (now === undefined || now === was) return undefined;
  const after = LANGUAGE_TAGS.test(now) ? slotsOf(now) : null;
  if (after === null || typeof after === "string") return null;
  const before = was === undefined ? null : slotsOf(was);
  const same =
    before !== null &&
    typeof before !== "string" &&
    [...after].every(([s, t]) => before.get(s) === t);
  return same ? undefined : [...after.values()].join(", ");
}

/** The protection a line's new text sets, nothing for the one it showed; or why a save cannot set it. */
function newEditing(
  was: string | undefined,
  now: string | undefined,
): Pick<SetProperties, "editing"> | string {
  if (now === undefined || now === was) return {};
  const before = was === undefined ? "none" : readEditing(was);
  if (before === null) return HELD_SAID;
  const editing = readEditing(now);
  return editing === null ? EDITING_SAID : editing === before ? {} : { editing };
}

/** The properties line's index and text, null when the file has none. */
function propertiesAt(text: string): { readonly k: number; readonly raw: string } | null {
  const lines = text.split("\n");
  const k = lines.findIndex(isPropertiesLine);
  return k < 0 ? null : { k, raw: lines[k] ?? "" };
}

/**
 * The last line's change: a set_properties of the file's properties it changed, and one of the languages, which a
 * save writes in a batch of its own (plan/cut.ts); or the problem that refuses it. `file`: the one the line is in.
 */
export function propertiesOutcome(
  file: string,
  was: string,
  now: string,
  anchor: AnchorId | undefined,
): FormatChange | FolderProblem | FolderNote | null {
  const a = propertiesAt(was);
  const b = propertiesAt(now);
  if (a === null || b?.raw === a.raw) return null;
  if (b === null) return { note: "properties_back", at: takenOutAt(was, now, a.k) };
  const at = { file, line: b.k + 1 };
  const before = readProperties(a.raw) ?? {};
  const after = readProperties(b.raw);
  const names = SHOWN_PROPERTIES.filter((n) => n !== "marked" && n !== "editing" && before[n] !== undefined);
  if (after === null || anchor === undefined || names.some((n) => after[n] === undefined))
    return problem(readOnly(PROPS_SAID), at, b.raw, a.raw);
  const language = newLanguages(before.language, after.language);
  if (language === null) return problem(readOnly(LANGUAGE_SAID), at, b.raw, a.raw);
  const unmark = unmarked(before.marked, after.marked);
  if (unmark === null)
    return problem(readOnly(markedSaid(before.marked)), at, b.raw, a.raw);
  const editing = newEditing(before.editing, after.editing);
  if (typeof editing === "string") return problem(readOnly(editing), at, b.raw, a.raw);
  const op: { -readonly [K in keyof SetProperties]: SetProperties[K] } = { op: "set_properties" };
  for (const n of FILE_PROPERTIES) {
    const text = after[n];
    if (text !== undefined && text !== (before[n] ?? "")) op[n] = text;
  }
  const languages: SetProperties = {
    op: "set_properties",
    ...(language === undefined ? {} : { language }),
    ...(unmark.length === 0 ? {} : { unmark }),
    ...editing,
  };
  const ops: SetProperties[] = [
    ...(Object.keys(op).length === 1 ? [] : [op]),
    ...(Object.keys(languages).length === 1 ? [] : [languages]),
  ];
  return ops.length === 0 ? null : { c: "format", anchor, at, ops };
}
