// Scripts, counted and never run: document-level JavaScript and the open action, field actions by trigger (formats /F,
// calculations /C, the rest), and page and annotation actions. A JavaScript action's /Next chain counts each script it
// holds.
import type { PdfHiddenFact } from "@agentic-office/contracts";
import { dictOf, type ObjectDoc, type PdfValue } from "../objects/index.ts";
import type { PdfScripts, TerminalField } from "./model.ts";
import type { AnnotRef } from "./notes.ts";
import type { PageNode } from "./pages.ts";
import { at, catalogOf, nameAt, nameTree, resolve } from "./values.ts";

/** How many JavaScript actions an action and its /Next chain hold. */
export function scriptsIn(doc: ObjectDoc, action: PdfValue | null, depth = 0): number {
  const a = resolve(doc, action);
  if (a === null || depth > 16) return 0;
  if (a.t === "array") return a.v.reduce((n, x) => n + scriptsIn(doc, x, depth + 1), 0);
  if (dictOf(a) === null) return 0;
  const own = nameAt(doc, a, "S") === "JavaScript" ? 1 : 0;
  return own + scriptsIn(doc, dictOf(a)?.get("Next") ?? null, depth + 1);
}

/** The JavaScript actions of an additional-actions dictionary, by trigger. */
function additional(doc: ObjectDoc, owner: PdfValue): Map<string, number> {
  const out = new Map<string, number>();
  for (const [trigger, action] of dictOf(at(doc, owner, "AA")) ?? []) {
    const n = scriptsIn(doc, action);
    if (n > 0) out.set(trigger, n);
  }
  return out;
}

const sum = (m: ReadonlyMap<string, number>, except: readonly string[] = []): number =>
  [...m].reduce((n, [k, v]) => (except.includes(k) ? n : n + v), 0);

export interface ScriptRead {
  readonly scripts: PdfScripts;
  readonly hidden: PdfHiddenFact[];
}

export function readScripts(
  doc: ObjectDoc,
  pages: readonly PageNode[],
  fields: readonly TerminalField[],
  annots: readonly AnnotRef[],
): ScriptRead {
  const catalog = catalogOf(doc) ?? { t: "null", v: null };
  const openAction = scriptsIn(doc, at(doc, catalog, "OpenAction"));
  const named = nameTree(doc, at(doc, at(doc, catalog, "Names"), "JavaScript"));
  const document =
    named.reduce((n, e) => n + scriptsIn(doc, e.value), 0) + sum(additional(doc, catalog));
  let formats = 0;
  let calculations = 0;
  let fieldOther = 0;
  const widgetRefs = new Set(fields.flatMap((f) => f.widgets));
  for (const f of fields) {
    const owners = new Set([f.ref, ...f.widgets]);
    for (const ref of owners) {
      const aa = additional(doc, { t: "ref", v: ref });
      formats += aa.get("F") ?? 0;
      calculations += aa.get("C") ?? 0;
      fieldOther += sum(aa, ["F", "C"]) + scriptsIn(doc, at(doc, { t: "ref", v: ref }, "A"));
    }
  }
  const page =
    pages.reduce((n, p) => n + sum(additional(doc, { t: "dict", v: p.dict })), 0) +
    annots
      .filter((a) => !widgetRefs.has(a.ref))
      .reduce(
        (n, a) =>
          n +
          scriptsIn(doc, at(doc, { t: "ref", v: a.ref }, "A")) +
          sum(additional(doc, { t: "ref", v: a.ref })),
        0,
      );
  const where = [
    ["open_action", openAction],
    ["document", document],
    ["field", formats + calculations + fieldOther],
    ["page", page],
  ] as const;
  return {
    scripts: { document: document + openAction, formats, calculations, other: fieldOther + page },
    hidden: where.flatMap(([w, count]) =>
      count > 0 ? [{ fact: "script" as const, where: w, count }] : [],
    ),
  };
}
