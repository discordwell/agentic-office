// The second layer kept in step: each filled field's bound datasets node gets the field's value (text as stored, a
// checkbox's on or off item, a choice's export values one a line, an exclusion group's chosen button's item), every
// AcroForm field bound to the same node follows it, and a node the data lacks is inserted where the merge would
// make it: under its data group, which is made with it where the data has none, as in a form nobody has filled in yet,
// and after the nodes of the fields before it in template order. All that the data lacks are made at once, as a field
// without a node takes one of its name that another left. The packet is spliced at token ranges, so every other byte of
// it stays.
import { zlibSync } from "fflate";
import type { FieldModel } from "@agentic-office/contracts";
import type { AnchorId, ObjRef } from "@agentic-office/types";
import { readXfa, xfaSources, type XfaRead, type XfaTemplateField } from "../form/index.ts";
import {
  dictOf,
  keyOf,
  nameOf,
  pdfDict,
  pdfName,
  refOf,
  withKey,
  type ObjectChange,
  type ObjectDoc,
  type PdfValue,
} from "../objects/index.ts";
import {
  childElements,
  decodeXmlBytes,
  elementRange,
  encodeXmlText,
  escapeText,
  lastChild,
  localName,
  replaceTokens,
  spliceXml,
  tagName,
  textContent,
  tokenizeXml,
  TOKEN,
  type XmlEncoding,
  type XmlSplice,
  type XmlTokens,
} from "../../xml/index.ts";
import type { Stored } from "./types.ts";

/** What a hybrid form's fill reads of its second layer. */
export interface XfaContext {
  readonly read: XfaRead;
  readonly datasets: {
    readonly ref: ObjRef;
    readonly text: string;
    readonly encoding: XmlEncoding;
    readonly tokens: XmlTokens;
    /** The packet's element, which holds the data and may hold what describes it. */
    readonly element: number;
  } | null;
  readonly template: {
    readonly tokens: XmlTokens;
    readonly fields: ReadonlyMap<string, XfaTemplateField>;
  } | null;
}

export function xfaContext(doc: ObjectDoc, fields: readonly FieldModel[]): XfaContext {
  const read = readXfa(
    doc,
    fields.map((f) => ({ anchor: f.anchor, fullName: f.fullName, kind: f.kind })),
  );
  const sources = xfaSources(doc);
  if (sources === null || !sources.ok || read.layer.kind !== "hybrid")
    return { read, datasets: null, template: null };
  const template = { tokens: sources.template.tokens, fields: read.template };
  const ds = sources.datasets;
  const bytes = ds === null ? null : doc.decoded(ds.ref);
  const text = bytes instanceof Uint8Array ? decodeXmlBytes(bytes) : null;
  const tokens = text?.ok === true ? tokenizeXml(text.text) : null;
  if (ds === null || text?.ok !== true || tokens?.ok !== true)
    return { read, datasets: null, template };
  return {
    read,
    datasets: {
      ref: ds.ref,
      text: text.text,
      encoding: text.encoding,
      tokens: tokens.tokens,
      element: ds.element,
    },
    template,
  };
}

const bare = (state: string): string => state.replace(/^\//u, "");

/** A button's on and off values: its <items>, else XFA's defaults 1 and 0 (XFA 3.3 checkButton, from memory). */
function buttonItems(t: XmlTokens, field: number): { readonly on: string; readonly off: string } {
  const items = childElements(t, field).find((c) => localName(tagName(t, c)) === "items");
  const values =
    items === undefined ? [] : childElements(t, items).map((c) => textContent(t, c).trim());
  return { on: values[0] ?? "1", off: values[1] ?? (values.length === 0 ? "0" : "") };
}

/** The buttons of an exclusion group, each with its on value. */
const groupButtons = (t: XmlTokens, group: number): { readonly on: string }[] =>
  childElements(t, group)
    .filter((c) => localName(tagName(t, c)) === "field")
    .map((c) => ({ on: buttonItems(t, c).on }));

/** The value a field's node holds when the field stores `s`. */
export function nodeValue(x: XfaContext, f: FieldModel, s: Stored): string {
  if (s.k === "text") return s.text;
  if (s.k === "chosen") return s.exports.join("\n");
  const own = x.template?.fields.get(f.fullName);
  const t = x.template?.tokens;
  if (own === undefined || t === undefined) return s.state === "/Off" ? "" : bare(s.state);
  if (own.kind === "field") {
    const items = buttonItems(t, own.element);
    return s.state === "/Off" ? items.off : items.on;
  }
  if (s.state === "/Off") return "";
  const buttons = groupButtons(t, own.element);
  const named = buttons.find((b) => b.on === bare(s.state));
  const at = f.widgets.findIndex((w) => w.onState === s.state);
  return named?.on ?? buttons[at]?.on ?? bare(s.state);
}

/** What a field that shares the node stores when the node holds `value`. */
export function sharerStored(x: XfaContext, f: FieldModel, value: string): Stored {
  if (f.kind === "text") return { k: "text", text: value };
  if (f.kind === "combo" || f.kind === "list")
    return { k: "chosen", exports: value === "" ? [] : value.split("\n") };
  const on = f.widgets.map((w) => w.onState).find((s) => s !== null) ?? null;
  const own = x.template?.fields.get(f.fullName);
  const t = x.template?.tokens;
  if (on === null) return { k: "state", state: "/Off" };
  if (own?.kind === "field" && t !== undefined)
    return { k: "state", state: buttonItems(t, own.element).on === value ? on : "/Off" };
  return { k: "state", state: bare(on) === value ? on : "/Off" };
}

/** A path's steps under the packet: "data/form1/Contact[1]" is data[0], form1[0], Contact[1]. */
function steps(path: string): { name: string; n: number }[] {
  return path
    .split("/")
    .map((s) => {
      const m = /^(.*?)(?:\[(\d+)\])?$/u.exec(s);
      return { name: m?.[1] ?? s, n: Number(m?.[2] ?? "0") };
    });
}

const named = (t: XmlTokens, el: number, name: string): number[] =>
  childElements(t, el).filter((c) => localName(tagName(t, c)) === name);

/** The splice that sets an existing node's text. */
const setNode = (t: XmlTokens, el: number, value: string): XmlSplice =>
  t.kind[el] === TOKEN.empty
    ? lastChild(t, el, escapeText(value))
    : replaceTokens(t, el + 1, t.pair[el] ?? el + 1, escapeText(value));

const XFA_DATA = "http://www.xfa.org/schema/xfa-data/1.0/";

/** An element that the data lacks: its text, or the elements in it by their names. */
interface Made {
  /** It holds elements, though none may be there yet. */
  readonly group: boolean;
  readonly kids: Map<string, Made[]>;
  text: string;
  /** The place in the template of the field it was made for first. */
  readonly order: number;
}

/** The elements that a packet has and those that are made in it, by the name of each. */
class Data {
  /** The new elements under each one there is. */
  readonly made = new Map<number, Map<string, Made[]>>();
  private readonly t: XmlTokens;
  private readonly packet: number;
  private readonly there = new Map<number, Map<string, number[]>>();
  constructor(t: XmlTokens, packet: number) {
    this.t = t;
    this.packet = packet;
  }

  named(el: number, name: string): readonly number[] {
    const had = this.there.get(el) ?? Map.groupBy(childElements(this.t, el), (c) => localName(tagName(this.t, c)));
    this.there.set(el, had);
    return had.get(name) ?? [];
  }

  /** Makes what the path of a node lacks. A step to the third of its name makes the first two as well, as a place in the data is counted. */
  make(w: NodeWrite): void {
    let at: number | null = this.packet;
    let kids = new Map<string, Made[]>();
    let last: Made | undefined;
    const path = steps(w.path);
    for (const [i, s] of path.entries()) {
      const had: readonly number[] = at === null ? [] : this.named(at, s.name);
      const there = had[s.n];
      if (there !== undefined) {
        at = there;
        continue;
      }
      if (at !== null) {
        kids = this.made.get(at) ?? new Map<string, Made[]>();
        this.made.set(at, kids);
        at = null;
      }
      const own = kids.get(s.name) ?? [];
      kids.set(s.name, own);
      while (had.length + own.length <= s.n) own.push({ group: i < path.length - 1, kids: new Map(), text: "", order: w.order });
      last = own[s.n - had.length];
      kids = last?.kids ?? kids;
    }
    if (last !== undefined) last.text = w.value;
  }
}

/** New elements of one name. `says`: what each has in its tag. A group with nothing in it says that it is one, or it would be read as an empty value. */
const madeXml = (tag: string, all: readonly Made[], says = ""): string =>
  all.map((m) => {
    const group = m.group && m.kids.size === 0 ? ` xmlns:xfa="${XFA_DATA}" xfa:dataNode="dataGroup"` : "";
    return `<${tag}${says}${group}>${m.group ? [...m.kids].map(([name, kids]) => madeXml(name, kids)).join("") : escapeText(m.text)}</${tag}>`;
  }).join("");

export interface NodeWrite {
  /** Null for a field of the template that the form has no field of its own for. */
  readonly anchor: AnchorId | null;
  readonly path: string;
  readonly value: string;
  /** The node's element, or null when the fill creates it. */
  readonly node: number | null;
  /** The field's place in the template. */
  readonly order: number;
}

/** What a field of the template is that holds no text: a node for one would take its picture or its caption off. */
const NO_TEXT = ["imageEdit", "button", "signature", "barcode"];

/** What a field of the template has of itself; null for one that holds no text. */
function preset(t: XmlTokens, f: XfaTemplateField): string | null {
  const kids = new Map(childElements(t, f.element).map((c) => [localName(tagName(t, c)), c] as const));
  const [ui, value] = [kids.get("ui"), kids.get("value")];
  if (ui !== undefined && childElements(t, ui).some((c) => NO_TEXT.includes(localName(tagName(t, c))))) return null;
  return f.kind === "field" && value !== undefined ? textContent(t, value).trim() : "";
}

/**
 * The writes; and where one of them makes a node, every other that the data lacks, each with what its field holds or the
 * template sets it. A program lets a field without a node take the nearest of its name, so one alone would be read as
 * another field's.
 */
export function withLacking(
  x: XfaContext,
  writes: readonly NodeWrite[],
  fields: ReadonlyMap<AnchorId, FieldModel>,
  now: (f: FieldModel) => Stored,
): readonly NodeWrite[] {
  if (x.template === null || writes.every((w) => w.node !== null)) return writes;
  const all = new Map(writes.map((w) => [w.path, w]));
  const owners = new Map([...x.read.bindings].flatMap(([a, b]) => (b.kind === "bound" ? [[b.path, a] as const] : [])));
  for (const f of x.template.fields.values()) {
    const b = f.binding;
    const own = b.kind === "bound" && b.node === null && !all.has(b.path) ? preset(x.template.tokens, f) : null;
    if (b.kind !== "bound" || own === null) continue;
    const owner = fields.get(owners.get(b.path) ?? ("" as AnchorId));
    const value = owner === undefined ? "" : nodeValue(x, owner, now(owner));
    all.set(b.path, { anchor: owner?.anchor ?? null, path: b.path, value: value === "" ? own : value, node: null, order: f.order });
  }
  return [...all.values()];
}

/** The datasets stream with every node write spliced in; null when nothing changes. */
export function splicedDatasets(
  doc: ObjectDoc,
  x: XfaContext,
  writes: readonly NodeWrite[],
): { readonly ref: ObjRef; readonly value: PdfValue } | { readonly failed: string } | null {
  const ds = x.datasets;
  if (writes.length === 0) return null;
  if (ds === null) return { failed: "the form's datasets packet cannot be read" };
  const t = ds.tokens;
  const data = new Data(t, ds.element);
  for (const w of writes.filter((n) => n.node === null).sort((a, b) => a.order - b.order)) data.make(w);
  const splices = writes.flatMap((w) => (w.node === null ? [] : [setNode(t, w.node, w.value)]));
  const tag = tagName(t, ds.element);
  const prefix = tag.slice(0, -localName(tag).length);
  const root = data.named(ds.element, "data")[0];
  // The data itself has the packet's prefix; what it holds is the form's own and is in no namespace.
  const xml = (parent: number, name: string, all: readonly Made[]): string => {
    if (parent !== ds.element) return madeXml(name, all, parent === root && prefix === "" ? ' xmlns=""' : "");
    const inner = all.flatMap((m) => [...m.kids]).map(([kid, kids]) => madeXml(kid, kids, prefix === "" ? ' xmlns=""' : "")).join("");
    return `<${prefix}${name}>${inner}</${prefix}${name}>`;
  };
  const bound = [...(x.template?.fields.values() ?? [])].flatMap((f) => (f.binding.kind === "bound" && f.binding.node !== null ? [{ node: f.binding.node, order: f.order }] : []));
  for (const [parent, made] of data.made) {
    if (t.kind[parent] === TOKEN.empty) {
      splices.push(lastChild(t, parent, [...made].map(([name, all]) => xml(parent, name, all)).join("")));
      continue;
    }
    // Each goes after the last one of its name, else after the last that is or holds the node of a field before it, else first.
    const kids = childElements(t, parent).map((c) => ({ c, first: bound.reduce((n, b) => (b.node >= c && b.node <= (t.pair[c] ?? c) ? Math.min(n, b.order) : n), Infinity) }));
    for (const [name, all] of made) {
      const after = data.named(parent, name).at(-1) ?? kids.findLast((k) => k.first < (all[0]?.order ?? 0))?.c;
      const at = after === undefined ? (t.start[parent + 1] ?? t.source.length) : elementRange(t, after).to;
      splices.push({ from: at, to: at, text: xml(parent, name, all) });
    }
  }
  const text = spliceXml(ds.text, splices);
  return { ref: ds.ref, value: streamOf(doc, ds.ref, encodeXmlText(text, ds.encoding)) };
}

/**
 * What taking the XFA layer out drops from the catalog's dictionaries: the /AcroForm's /XFA, and the usage rights
 * signature in /Perms, whose rights Reader grants only to the form as signed, so it would say the form changed.
 */
export const XFA_OUT: ReadonlyMap<string, ReadonlySet<string>> = new Map([
  ["AcroForm", new Set(["XFA"])],
  ["Perms", new Set(["UR3", "UR"])],
]);

/**
 * The changes that take the form's XFA layer out (FillPlan.xfaOut): each of XFA_OUT's dictionaries less its keys, in
 * its own object, or in the catalog where the catalog holds it directly; none for a file with neither.
 */
export function xfaOutChanges(doc: ObjectDoc): ObjectChange[] {
  const root = refOf(keyOf(doc.trailer, "Root"));
  const catalog = root === null ? null : doc.get(root);
  if (root === null || catalog === null) return [];
  const out: ObjectChange[] = [];
  let direct = catalog;
  for (const [key, keys] of XFA_OUT) {
    const v = keyOf(catalog, key);
    const at = refOf(v);
    const d = dictOf(at === null ? v : doc.get(at));
    if (d === null || ![...keys].some((k) => d.has(k))) continue;
    const value = pdfDict([...d].filter(([k]) => !keys.has(k)));
    if (at !== null) out.push({ ref: at, value, why: "xfa_out" });
    else direct = withKey(direct, key, value);
  }
  return direct === catalog ? out : [...out, { ref: root, value: direct, why: "xfa_out" }];
}

/** The datasets stream's new version: its dictionary kept, its data Flate-compressed when it was. */
function streamOf(doc: ObjectDoc, ref: ObjRef, data: Uint8Array): PdfValue {
  const old = doc.get(ref);
  const dict = new Map(dictOf(old) ?? []);
  const flate = nameOf(dict.get("Filter") ?? null) === "FlateDecode";
  dict.delete("Length");
  dict.delete("DecodeParms");
  if (flate) dict.set("Filter", pdfName("FlateDecode"));
  else dict.delete("Filter");
  return { t: "stream", v: { dict, raw: flate ? zlibSync(data) : data } };
}

/** The element a data path names under the packet's, or null. */
function nodeAt(t: XmlTokens, packet: number, path: string): number | null {
  let at = packet;
  for (const s of steps(path)) {
    const next = named(t, at, s.name)[s.n];
    if (next === undefined) return null;
    at = next;
  }
  return at;
}

/** What `doc`'s datasets packet holds at each path: the node's text, or null when it has no such node. */
export function datasetsValues(
  doc: ObjectDoc,
  paths: readonly string[],
): ReadonlyMap<string, string | null> | { readonly failed: string } {
  const sources = xfaSources(doc);
  const ds = sources !== null && sources.ok ? sources.datasets : null;
  if (ds === null) return { failed: "the file has no datasets packet" };
  const t = ds.tokens;
  return new Map(
    paths.map((p) => {
      const el = nodeAt(t, ds.element, p);
      return [p, el === null ? null : textContent(t, el)] as const;
    }),
  );
}
