// The second layer as the form model holds it: the hybrid form's datasets and template packets, each AcroForm field's
// node by the merge's binding, the fields that share it, and the counts the header prints. A field whose node cannot be
// found is unresolved, and its fill is refused with xfa_unbound, unless no template field names it.
import type { FieldKind, XfaLayer, XfaNode } from "@agentic-office/contracts";
import type { AnchorId } from "@agentic-office/types";
import { fileKind, type ObjectDoc } from "../../objects/index.ts";
import { bindTemplate, type XfaBindingRead, type XfaTemplateField } from "./bind.ts";
import { scriptsItself, xfaCalcs, type XfaCalcs } from "./calc.ts";
import { xfaSources } from "./packets.ts";

export interface XfaField {
  readonly anchor: AnchorId;
  readonly fullName: string;
  readonly kind: FieldKind;
}
export interface XfaRead {
  readonly layer: XfaLayer;
  readonly nodes: ReadonlyMap<AnchorId, XfaNode>;
  /** Each bound field's node element in the datasets packet's tokens, for the splice. */
  readonly bindings: ReadonlyMap<AnchorId, XfaBindingRead>;
  /** The template's fields by SOM name, from the walk that bound them; empty without a readable template. */
  readonly template: ReadonlyMap<string, XfaTemplateField>;
  /** The template's calculate scripts, by the AcroForm field of the same name. */
  readonly calcs: XfaCalcs;
  /** The template computes or checks a value with a script of its own (scriptsItself). */
  readonly scripted: boolean;
}

const NONE: XfaNode = { kind: "none" };
const fillable = (k: FieldKind): boolean => k !== "signature" && k !== "push_button";

const NO_TEMPLATE_FIELD = "no template field has this field's name";
const NO_DATA = "the form has no datasets packet";
/**
 * Why an unresolved field has no place in the XFA data, as a field bound to none has: a fill writes it in the AcroForm
 * layer and says so, one rule for all.
 */
export const NO_PLACE: ReadonlySet<string> = new Set([NO_TEMPLATE_FIELD, NO_DATA]);

function nodeOf(f: XfaField, b: XfaBindingRead | undefined): XfaBindingRead {
  if (b !== undefined) return b;
  return fillable(f.kind) ? { kind: "unresolved", why: NO_TEMPLATE_FIELD } : { kind: "none" };
}

export function readXfa(doc: ObjectDoc, fields: readonly XfaField[]): XfaRead {
  const none = {
    layer: { kind: "none" } as const,
    nodes: new Map(),
    bindings: new Map(),
    template: new Map(),
    calcs: { byField: new Map(), order: [] },
    scripted: false,
  };
  const sources = xfaSources(doc);
  if (sources === null) return none;
  if (fileKind(doc) === "xfa_dynamic") return { ...none, layer: { kind: "dynamic" } };
  if (!sources.ok || sources.datasets === null) {
    const why = sources.ok ? NO_DATA : sources.why;
    const nodes = new Map<AnchorId, XfaNode>(
      fields.map((f) => [f.anchor, fillable(f.kind) ? { kind: "unresolved", why } : NONE]),
    );
    return { ...none, layer: unreadable(sources, fields, nodes), nodes, scripted: sources.ok && scriptsItself(sources.template.tokens) };
  }
  const template = bindTemplate(sources.template, sources.datasets);
  const read = new Map(fields.map((f) => [f.anchor, nodeOf(f, template.get(f.fullName)?.binding)]));
  const byPath = new Map<string, AnchorId[]>();
  for (const [a, b] of read)
    if (b.kind === "bound") byPath.set(b.path, [...(byPath.get(b.path) ?? []), a]);
  const nodes = new Map<AnchorId, XfaNode>();
  const bindings = new Map<AnchorId, XfaBindingRead>();
  for (const [a, b] of read) {
    if (b.kind !== "bound") {
      nodes.set(a, b);
      continue;
    }
    bindings.set(a, b);
    const shared = (byPath.get(b.path) ?? []).filter((x) => x !== a);
    nodes.set(a, { kind: "bound", path: b.path, rule: b.rule, shared, exists: b.exists });
  }
  const bound = [...read.values()].filter((b) => b.kind === "bound");
  return {
    layer: {
      kind: "hybrid",
      datasets: sources.datasets.ref,
      template: sources.template.ref,
      bound: bound.length,
      sharedNodes: [...byPath.values()].filter((fs) => fs.length > 1).length,
      missingNodes: new Set(bound.filter((b) => !b.exists).map((b) => b.path)).size,
      unresolved: [...nodes].flatMap(([a, n]) => (n.kind === "unresolved" ? [a] : [])),
    },
    nodes,
    bindings,
    template,
    calcs: xfaCalcs(
      sources.template.tokens,
      template,
      new Map(fields.map((f) => [f.fullName, f.anchor])),
    ),
    scripted: scriptsItself(sources.template.tokens),
  };
}

/** A hybrid form whose packets cannot be read: every fillable field unresolved, under the refs that were found. */
function unreadable(
  sources: Exclude<ReturnType<typeof xfaSources>, null>,
  fields: readonly XfaField[],
  nodes: ReadonlyMap<AnchorId, XfaNode>,
): XfaLayer {
  const ref = sources.ok ? sources.template.ref : sources.ref;
  // No stream at all: /XFA names nothing a viewer could draw from, so the form has no second layer.
  if (ref === null) return { kind: "none" };
  return {
    kind: "hybrid",
    datasets: ref,
    template: ref,
    bound: 0,
    sharedNodes: 0,
    missingNodes: 0,
    unresolved: fields.flatMap((f) =>
      nodes.get(f.anchor)?.kind === "unresolved" ? [f.anchor] : [],
    ),
  };
}
