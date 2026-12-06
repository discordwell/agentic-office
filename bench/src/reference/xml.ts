// A small XML tree on saxes: a strict, namespace-aware parser and its serialiser. Serialising an unedited tree gives
// back the generators' own bytes, so an edited part differs from its input only where an edit landed.
import { SaxesParser, type SaxesTagNS } from "saxes";

export interface XAttr {
  readonly name: string;
  readonly local: string;
  readonly uri: string;
  value: string;
}
export interface XElement {
  readonly kind: "el";
  name: string;
  local: string;
  uri: string;
  attrs: XAttr[];
  children: XNode[];
}
export interface XText {
  readonly kind: "text";
  text: string;
}
export type XNode = XElement | XText;
export interface XDoc {
  readonly decl: string | null;
  readonly root: XElement;
}

export const W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
export const XML_NS = "http://www.w3.org/XML/1998/namespace";

/** Throws on any well-formedness or namespace error, an unbound prefix included. */
export function parseXml(text: string): XDoc {
  const parser = new SaxesParser({ xmlns: true, position: false });
  let decl: string | null = null;
  let root: XElement | null = null;
  const stack: XElement[] = [];
  parser.on("xmldecl", (d) => {
    const parts = [`version="${d.version ?? "1.0"}"`];
    if (d.encoding !== undefined) parts.push(`encoding="${d.encoding}"`);
    if (d.standalone !== undefined) parts.push(`standalone="${d.standalone}"`);
    decl = `<?xml ${parts.join(" ")}?>`;
  });
  parser.on("opentag", (tag: SaxesTagNS) => {
    const el: XElement = {
      kind: "el",
      name: tag.name,
      local: tag.local,
      uri: tag.uri,
      attrs: Object.values(tag.attributes).map((a) => ({
        name: a.name,
        local: a.local,
        uri: a.uri,
        value: a.value,
      })),
      children: [],
    };
    const parent = stack.at(-1);
    if (parent === undefined) root = el;
    else parent.children.push(el);
    stack.push(el);
  });
  parser.on("closetag", () => {
    stack.pop();
  });
  const onText = (t: string): void => {
    const parent = stack.at(-1);
    if (parent !== undefined) parent.children.push({ kind: "text", text: t });
  };
  parser.on("text", onText);
  parser.on("cdata", onText);
  parser.on("error", (e) => {
    throw e;
  });
  parser.write(text).close();
  if (root === null) throw new Error("XML has no root element");
  return { decl, root };
}

// The generator writes with these too, so a parsed and re-serialised generated part is byte-identical.
export const escText = (s: string): string =>
  s.replaceAll("&", "&amp;").replaceAll("<", "&lt;").replaceAll(">", "&gt;");
export const escAttr = (s: string): string =>
  s.replaceAll("&", "&amp;").replaceAll("<", "&lt;").replaceAll('"', "&quot;");

export function serializeElement(el: XElement): string {
  const attrs = el.attrs.map((a) => ` ${a.name}="${escAttr(a.value)}"`).join("");
  if (el.children.length === 0) return `<${el.name}${attrs}/>`;
  const inner = el.children
    .map((c) => (c.kind === "text" ? escText(c.text) : serializeElement(c)))
    .join("");
  return `<${el.name}${attrs}>${inner}</${el.name}>`;
}

/** The declaration, a CRLF as Word writes it, then the root. */
export function serializeXml(doc: XDoc): string {
  return `${doc.decl === null ? "" : `${doc.decl}\r\n`}${serializeElement(doc.root)}`;
}

// Plain booleans, not type guards: a guard's false branch would narrow an element to never.
export const isEl = (n: XNode | undefined, uri: string, local: string): boolean =>
  n !== undefined && n.kind === "el" && n.uri === uri && n.local === local;
export const isW = (n: XNode | undefined, local: string): boolean => isEl(n, W, local);
export const elements = (el: XElement): XElement[] =>
  el.children.filter((c): c is XElement => c.kind === "el");
export const childW = (el: XElement, local: string): XElement | undefined =>
  el.children.find((c): c is XElement => isW(c, local));
export const attr = (el: XElement, local: string, uri: string = W): string | undefined =>
  el.attrs.find((a) => a.local === local && a.uri === uri)?.value;

/** The text of an element, concatenated through its descendants. */
export function textOf(el: XElement): string {
  return el.children.map((c) => (c.kind === "text" ? c.text : textOf(c))).join("");
}

/** Every element under `el`, depth first, with its ancestors (nearest last). */
export function* walk(
  el: XElement,
  ancestors: readonly XElement[] = [],
): Generator<{ readonly el: XElement; readonly ancestors: readonly XElement[] }> {
  for (const c of el.children) {
    if (c.kind !== "el") continue;
    yield { el: c, ancestors };
    yield* walk(c, [...ancestors, c]);
  }
}
