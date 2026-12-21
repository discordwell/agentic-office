// The layers (optional content, ISO 32000-1 8.11) of every file of a page list as one /OCProperties: the groups the
// result's pages hold, each shown or not as its own file shows it. A group no kept page holds is not listed, so no
// layer of a page taken out is named in the result.
import type { ObjRef } from "@agentic-office/types";
import {
  arrayOf,
  dictOf,
  nameOf,
  pdfArray,
  pdfDict,
  pdfName,
  pdfRef,
  refOf,
  sameValue,
  type ObjectDoc,
  type PdfValue,
} from "../objects/index.ts";
import { arrayAt, at, catalogOf, nameAt, resolve, textAt } from "../read/values.ts";
import type { Copier } from "./copy.ts";

/** A file whose pages the result holds, once they are copied. */
export interface LayerPart {
  readonly doc: ObjectDoc;
  readonly copy: Copier;
  /** An action the file runs on opening that the result does not run. */
  readonly opens: PdfValue | null;
}

/** One file's layers that the result holds: how many, and the names of those switched off. */
export interface LayerFacts {
  readonly count: number;
  readonly off: readonly string[];
}

/** One configuration of a part's groups: each group the result holds, to whether it is on. */
interface Opening {
  readonly part: LayerPart;
  readonly dict: PdfValue | null;
  readonly on: ReadonlyMap<ObjRef, boolean>;
}

const propsOf = (doc: ObjectDoc): PdfValue | null => at(doc, catalogOf(doc), "OCProperties");
const refsAt = (doc: ObjectDoc, v: PdfValue | null, key: string): ObjRef[] =>
  arrayAt(doc, v, key).flatMap((x) => refOf(x) ?? []);

/** The part's listed groups that the result holds, in the file's order. */
const heldGroups = (p: LayerPart): ObjRef[] =>
  refsAt(p.doc, propsOf(p.doc), "OCGs").filter((r) => p.copy.held(r) !== null);

/** The names of a /Intent, a name or an array of them; a group or configuration with none is for /View. */
function intentsOf(doc: ObjectDoc, v: PdfValue | null): string[] {
  const own = at(doc, v, "Intent");
  if (own === null) return ["View"];
  return own.t === "array" ? own.v.flatMap((x) => nameOf(resolve(doc, x)) ?? []) : [nameOf(own) ?? "View"];
}

/** The states the action a file runs on opening sets (/SetOCGState), over those its configuration gives. */
function setOnOpening(p: LayerPart, on: Map<ObjRef, boolean>): void {
  if (nameAt(p.doc, p.opens, "S") !== "SetOCGState") return;
  let to = "ON";
  for (const v of arrayAt(p.doc, p.opens, "State")) {
    if (v.t === "name") to = v.v;
    else if (v.t === "ref" && on.has(v.v)) on.set(v.v, to === "Toggle" ? on.get(v.v) !== true : to === "ON");
  }
}

function configOf(part: LayerPart, dict: PdfValue | null): Opening {
  const { doc } = part;
  const base = nameAt(doc, dict, "BaseState") !== "OFF";
  const on = new Map(heldGroups(part).map((r) => [r, base] as const));
  for (const [key, state] of [["ON", true], ["OFF", false]] as const)
    for (const r of refsAt(doc, dict, key)) if (on.has(r)) on.set(r, state);
  setOnOpening(part, on);
  return { part, dict, on };
}

/** A list of groups, nested lists and labels with only the groups the result holds; a list left empty goes. */
function held(p: LayerPart, items: readonly PdfValue[], depth = 0): PdfValue[] {
  const out: PdfValue[] = [];
  let gone = false;
  for (const item of items) {
    const ref = refOf(item);
    const to = ref === null ? null : p.copy.held(ref);
    const list = arrayOf(resolve(p.doc, item));
    if (to !== null) out.push(pdfRef(to));
    else if (item.t === "str") out.push(item);
    else if (list !== null && depth < 32) {
      const kept = held(p, list, depth + 1);
      const empty = kept.every((x) => x.t === "str");
      // The groups nested under one that is gone take its place, as they would else nest under the one before it.
      if (!empty) out.push(...(gone && kept[0]?.t !== "str" ? kept : [pdfArray(kept)]));
    }
    gone = ref !== null && to === null && list === null;
  }
  return out;
}

/** A configuration's automatic states: each event's groups the result holds, an event left with none gone. */
function autoStates(c: Opening): PdfValue[] {
  const { doc } = c.part;
  return arrayAt(doc, c.dict, "AS").flatMap((v) => {
    const groups = held(c.part, arrayAt(doc, v, "OCGs"));
    if (groups.length === 0) return [];
    const use = [...(dictOf(resolve(doc, v)) ?? [])].filter(([k]) => k !== "OCGs");
    return [
      pdfDict([
        ...use.map(([k, x]) => [k, c.part.copy.value(x)] as const),
        ["OCGs", pdfArray(groups)],
      ]),
    ];
  });
}

/** The configurations of several files as one: each group in the state its own file gives it. */
function joined(configs: readonly Opening[]): PdfValue {
  const lists = (key: string): PdfValue[] =>
    configs.flatMap((c) => held(c.part, arrayAt(c.part.doc, c.dict, key)));
  const intents = new Set(configs.flatMap((c) => intentsOf(c.part.doc, c.dict)));
  // A group its own file's configuration has no say over shows there, off or not, and shows here where another's has.
  const shows = (c: Opening, r: ObjRef): boolean => {
    const of = intentsOf(c.part.doc, { t: "ref", v: r });
    const matched = (by: Iterable<string>): boolean => [...by].some((i) => i === "All" || of.includes(i));
    return !matched(intentsOf(c.part.doc, c.dict)) && matched(intents);
  };
  const off = configs.flatMap((c) =>
    [...c.on].flatMap(([r, on]) => (on || shows(c, r) ? [] : (c.part.copy.held(r) ?? []))),
  );
  // What names or sets the whole configuration stays where every file says the same of it.
  const shared = ["Name", "Creator", "ListMode"].flatMap((key) => {
    const [first = null, ...rest] = configs.map((c) => at(c.part.doc, c.dict, key));
    return first !== null && rest.every((v) => v !== null && sameValue(first, v)) ? [[key, first] as const] : [];
  });
  const arrays: (readonly [string, PdfValue[]])[] = [
    ["OFF", off.map(pdfRef)],
    ["Order", lists("Order")],
    ["RBGroups", lists("RBGroups")],
    ["Locked", lists("Locked")],
    ["AS", configs.flatMap(autoStates)],
  ];
  return pdfDict([
    ...shared,
    ...(configs.some((c) => dictOf(c.dict)?.has("Intent") === true)
      ? [["Intent", pdfArray([...intents].map(pdfName))] as const]
      : []),
    ...arrays.flatMap(([k, v]) => (v.length === 0 ? [] : [[k, pdfArray(v)] as const])),
  ]);
}

/** One /OCProperties for the layers of every part; null when no kept page holds one. */
export function layersOf(parts: readonly LayerPart[]): PdfValue | null {
  const layered = parts.filter((p) => heldGroups(p).length > 0);
  if (layered.length === 0) return null;
  const first = (p: LayerPart): Opening => configOf(p, at(p.doc, propsOf(p.doc), "D"));
  const others = layered.map((p) => arrayAt(p.doc, propsOf(p.doc), "Configs"));
  const configs = Array.from({ length: Math.max(...others.map((o) => o.length)) }, (_, k) =>
    joined(layered.map((p, i) => (others[i]?.[k] === undefined ? first(p) : configOf(p, others[i][k])))),
  );
  return pdfDict([
    ["OCGs", pdfArray(layered.flatMap((p) => heldGroups(p).flatMap((r) => p.copy.held(r) ?? [])).map(pdfRef))],
    ["D", joined(layered.map(first))],
    ...(configs.length === 0 ? [] : [["Configs", pdfArray(configs)] as const]),
  ]);
}

/** What the receipt says of one part's layers. */
export function layerFacts(p: LayerPart): LayerFacts {
  const { on } = configOf(p, at(p.doc, propsOf(p.doc), "D"));
  const off = [...on].flatMap(([r, shown]) =>
    shown ? [] : [textAt(p.doc, { t: "ref", v: r }, "Name") ?? ""],
  );
  return { count: on.size, off };
}
