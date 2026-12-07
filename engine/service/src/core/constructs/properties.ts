// set_properties resolved: each property the op names whose text differs from the file's, with the text it has now.
// A property whose part the file lacks has "" and the write makes the part, as Word writes both parts in every file
// it saves; one whose part does not read is refused. The languages are the styles part's (styles/language.ts): their
// change is a definition the batch writes with the others, and a format change of each run that carried an old one.
import type { ReceiptNote } from "@agentic-office/contracts";
import type { OpId, SetProperties } from "@agentic-office/types";
import { FILE_PROPERTIES, fileProperties, PROPERTY_AT, type FileProperty } from "../opc/index.ts";
import { found, refuse, type Context, type Found } from "../ops/targets.ts";
import type { Relanguage } from "../styles/define.ts";
import { documentLanguages, slotsOf, stylesPart } from "../styles/language.ts";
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
}

/**
 * The languages' change, each tag to the slot of its kind, or the problem that refuses it; null when the op names
 * none or the file has each.
 */
function languageChange(c: Context, op: SetProperties, index: number): Found<Relanguage> | null {
  if (op.language === undefined) return null;
  const at = `ops[${index}].language`;
  const before = documentLanguages(c.state.doc);
  if (before === undefined || stylesPart(c.state.doc) === null)
    return refuse(
      issue(
        at,
        "this file's styles part is missing or does not read as XML",
        "a file saved by Word, which writes one that does",
      ),
    );
  const after = slotsOf(op.language);
  if (typeof after === "string")
    return refuse(issue(at, after, "one Latin, one East Asian and one complex-script language"));
  const changes = [...after]
    .filter(([slot, to]) => before[slot] !== to)
    .map(([slot, to]) => ({ slot, from: before[slot], to }));
  return changes.length === 0 ? null : found<Relanguage>({ k: "language", changes });
}

export function resolveProperties(
  c: Context,
  op: SetProperties,
  index: number,
  id: OpId,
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
          `this file's ${PROPERTY_AT[name].part} does not read as XML`,
          "a file saved by Word, which writes one that does",
        ),
      );
    if (before !== after) set.push({ name, before, after });
  }
  const language = languageChange(c, op, index);
  if (language !== null && !language.ok) return refuse(language.reason);
  if (set.length === 0 && language === null)
    return refuse({ code: "no_change", index, why: "same_text" });
  const defines = language === null ? {} : { defines: [language.value] };
  return found({ k: "properties", index, op: id, notes: [], set, ...defines });
}
