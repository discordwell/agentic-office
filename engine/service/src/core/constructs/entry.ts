// set_custom_xml resolved: one entry of the entries part in a namespace, added, replaced or removed. The part is
// found by its root's namespace (wml/custom-xml.ts); a namespace no part has gets a new part on write.
import type { ReceiptNote } from "@agentic-office/contracts";
import type { OpId, SetCustomXml } from "@agentic-office/types";
import { found, refuse, type Context, type Found } from "../ops/targets.ts";
import { customXmlPartIn, entriesOf, type CustomXmlPart, type Entry } from "../wml/index.ts";
import { issue } from "./words.ts";

export interface EntryPlan {
  readonly k: "entry";
  readonly index: number;
  readonly op: OpId;
  readonly notes: readonly ReceiptNote[];
  readonly namespace: string;
  readonly key: string;
  readonly value: string | null;
  /** The part that holds the namespace, null when the package has none yet. */
  readonly part: CustomXmlPart | null;
  /** The entry the key names now, null when there is none. */
  readonly entry: Entry | null;
}

export function resolveEntry(
  c: Context,
  op: SetCustomXml,
  index: number,
  id: OpId,
): Found<EntryPlan> {
  const path = `ops[${index}]`;
  const part = customXmlPartIn(c.state.doc, op.namespace);
  const entries = part === null ? [] : entriesOf(part);
  if (entries === null)
    return refuse(
      issue(
        `${path}.namespace`,
        `the custom XML part in "${op.namespace}" is not an entries list`,
        'a namespace whose part holds <entry key="…"> elements, or one no part uses',
      ),
    );
  const entry = entries.find((e) => e.key === op.key) ?? null;
  if ((entry?.value ?? null) === op.value)
    return refuse({ code: "no_change", index, why: "same_text" });
  return found({
    k: "entry",
    index,
    op: id,
    notes: [],
    namespace: op.namespace,
    key: op.key,
    value: op.value,
    part,
    entry,
  });
}
