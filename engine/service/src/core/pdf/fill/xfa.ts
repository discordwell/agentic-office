// The second layer kept in step: each filled field's bound datasets node gets the field's value (text as stored, a
// checkbox's on or off item, a choice's export values one a line, an exclusion group's chosen button's item), every
// AcroForm field bound to the same node follows it, and a node the data lacks is inserted where the merge would
// make it: under its data group, after the nodes of the fields before it in template order. The packet is spliced
// at token ranges, so every other byte of it stays.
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
  /** Each field's full name: its template field's SOM name on a hybrid form. */
  readonly names: ReadonlyMap<AnchorId, string>;
  readonly datasets: {
    readonly ref: ObjRef;
    readonly text: string;
    readonly encoding: XmlEncoding;
    readonly tokens: XmlTokens;
    readonly data: number | null;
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
  const names = new Map(fields.map((f) => [f.anchor, f.fullName]));
  const sources = xfaSources(doc);
  if (sources === null || !sources.ok || read.layer.kind !== "hybrid")
    return { read, names, datasets: null, template: null };
  const template = { tokens: sources.template.tokens, fields: read.template };
  const ds = sources.datasets;
  const bytes = ds === null ? null : doc.decoded(ds.ref);
  const text = bytes instanceof Uint8Array ? decodeXmlBytes(bytes) : null;
  const tokens = text?.ok === true ? tokenizeXml(text.text) : null;
  if (ds === null || text?.ok !== true || tokens?.ok !== true)
    return { read, names, datasets: null, template };
  const data =
    childElements(tokens.tokens, ds.element).find(
      (c) => localName(tagName(tokens.tokens, c)) === "data",
    ) ?? null;
  return {
    read,
    names,
    datasets: {
      ref: ds.ref,
      text: text.text,
      encoding: text.encoding,
      tokens: tokens.tokens,
      data,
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

/** A path's steps under data: "data/form1/Contact[1]/Alternate" is form1[0], Contact[1], Alternate[0]. */
function steps(path: string): { name: string; n: number }[] {
  return path
    .split("/")
    .slice(1)
    .map((s) => {
      const m = /^(.*?)(?:\[(\d+)\])?$/u.exec(s);
      return { name: m?.[1] ?? s, n: Number(m?.[2] ?? "0") };
    });
}

const named = (t: XmlTokens, el: number, name: string): number[] =>
  childElements(t, el).filter((c) => localName(tagName(t, c)) === name);

/** The splice that sets an existing node's text. */
function setNode(t: XmlTokens, el: number, value: string): XmlSplice {
  const text = escapeText(value);
  if (t.kind[el] === TOKEN.empty) {
    const tag = tagName(t, el);
    const open = t.source.slice(t.start[el] ?? 0, t.start[el + 1] ?? 0).replace(/\s*\/>$/u, ">");
    return replaceTokens(t, el, el + 1, `${open}${text}</${tag}>`);
  }
  return replaceTokens(t, el + 1, t.pair[el] ?? el + 1, text);
}

/** Where a missing node goes in `parent`: after the last child bound to a field earlier in template order. */
function insertAt(t: XmlTokens, parent: number, before: ReadonlySet<number>): number {
  const kids = childElements(t, parent);
  const after = kids.filter((c) => before.has(c)).at(-1);
  if (after !== undefined) return elementRange(t, after).to;
  return t.kind[parent] === TOKEN.empty ? -1 : (t.start[parent + 1] ?? t.source.length);
}

/** The splice that inserts a missing node, and any data groups its path needs, under the deepest group there is. */
function addNode(
  t: XmlTokens,
  data: number,
  path: string,
  value: string,
  before: ReadonlySet<number>,
): XmlSplice | null {
  let at = data;
  const path_ = steps(path);
  for (const [i, s] of path_.entries()) {
    const next = named(t, at, s.name)[s.n];
    if (next !== undefined && i < path_.length - 1) {
      at = next;
      continue;
    }
    if (next !== undefined || s.n > named(t, at, s.name).length) return null;
    const rest = path_.slice(i);
    const leaf = rest.at(-1)?.name ?? s.name;
    const inner = `<${leaf}>${escapeText(value)}</${leaf}>`;
    const xml = rest.slice(0, -1).reduceRight((acc, g) => `<${g.name}>${acc}</${g.name}>`, inner);
    const where = insertAt(t, at, before);
    return where < 0 ? null : { from: where, to: where, text: xml };
  }
  return null;
}

export interface NodeWrite {
  readonly anchor: AnchorId;
  readonly path: string;
  readonly value: string;
  /** The node's element, or null when the fill creates it. */
  readonly node: number | null;
}

/** The datasets stream with every node write spliced in; null when nothing changes or a node cannot be placed. */
export function splicedDatasets(
  doc: ObjectDoc,
  x: XfaContext,
  writes: readonly NodeWrite[],
): { readonly ref: ObjRef; readonly value: PdfValue } | { readonly failed: string } | null {
  const ds = x.datasets;
  if (writes.length === 0) return null;
  if (ds === null || ds.data === null)
    return { failed: "the form's datasets packet cannot be read" };
  const order = (a: AnchorId): number => x.template?.fields.get(x.names.get(a) ?? "")?.order ?? -1;
  const splices: XmlSplice[] = [];
  const seen = new Set<string>();
  for (const w of writes) {
    if (seen.has(w.path)) continue;
    seen.add(w.path);
    if (w.node !== null) {
      splices.push(setNode(ds.tokens, w.node, w.value));
      continue;
    }
    const earlier = new Set(
      [...x.read.bindings].flatMap(([a, b]) =>
        b.kind === "bound" && b.node !== null && order(a) < order(w.anchor) ? [b.node] : [],
      ),
    );
    const added = addNode(ds.tokens, ds.data, w.path, w.value, earlier);
    if (added === null) return { failed: `the data node ${w.path} cannot be placed` };
    splices.push(added);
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

/** The element a data path names under the data element, or null. */
export function nodeAt(t: XmlTokens, data: number, path: string): number | null {
  let at = data;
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
  const data = childElements(t, ds.element).find((c) => localName(tagName(t, c)) === "data");
  if (data === undefined) return { failed: "the datasets packet has no data element" };
  return new Map(
    paths.map((p) => {
      const el = nodeAt(t, data, p);
      return [p, el === null ? null : textContent(t, el)] as const;
    }),
  );
}
