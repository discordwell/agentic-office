// set_properties resolved: each property the op names whose text differs from the file's, with the text it has now.
// A property whose part the file lacks has "" and the write makes the part, as Word writes both parts in every file
// it saves; one whose part does not read is refused.
import type { ReceiptNote } from "@agentic-office/contracts";
import type { OpId, SetProperties } from "@agentic-office/types";
import { FILE_PROPERTIES, fileProperties, PROPERTY_AT, type FileProperty } from "../opc/index.ts";
import { found, refuse, type Context, type Found } from "../ops/targets.ts";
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
  if (set.length === 0) return refuse({ code: "no_change", index, why: "same_text" });
  return found({ k: "properties", index, op: id, notes: [], set });
}
