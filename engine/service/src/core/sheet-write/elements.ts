// A small element tree for the attribute-only entries of styles.xml (xf, font, fill, numFmt): read from tokens,
// compared by a canonical form, and written back with the part's prefix. None of them holds character data.
import {
  attributesOf,
  childElements,
  decodeAttribute,
  escapeAttribute,
  localName,
  tagName,
  type XmlTokens,
} from "../xml/index.ts";

export interface El {
  readonly name: string;
  readonly attrs: ReadonlyMap<string, string>;
  readonly kids: readonly El[];
}

export function readEl(t: XmlTokens, i: number): El {
  return {
    name: localName(tagName(t, i)),
    attrs: new Map(attributesOf(t, i).map((a) => [a.name, decodeAttribute(a.raw)])),
    kids: childElements(t, i).map((k) => readEl(t, k)),
  };
}

/** Equal entries have equal keys: attributes in name order, children in name order (CT_Font is a choice set). */
export function keyOf(e: El): string {
  const attrs = [...e.attrs].sort(([a], [b]) => (a < b ? -1 : a > b ? 1 : 0));
  const kids = e.kids.map(keyOf).sort();
  return `${e.name}[${attrs.map(([k, v]) => `${k}=${v}`).join(",")}](${kids.join(",")})`;
}

export function writeEl(e: El, prefix: string): string {
  const attrs = [...e.attrs].map(([k, v]) => ` ${k}="${escapeAttribute(v, '"')}"`).join("");
  const tag = `${prefix}${e.name}`;
  return e.kids.length === 0
    ? `<${tag}${attrs}/>`
    : `<${tag}${attrs}>${e.kids.map((k) => writeEl(k, prefix)).join("")}</${tag}>`;
}

export function withAttr(e: El, name: string, value: string | null): El {
  const attrs = new Map(e.attrs);
  if (value === null) attrs.delete(name);
  else attrs.set(name, value);
  return { ...e, attrs };
}

export const el = (name: string, attrs: Record<string, string> = {}, kids: El[] = []): El => ({
  name,
  attrs: new Map(Object.entries(attrs)),
  kids,
});

/** The children with `name` replaced by `next` in place, or `next` put before the first of `before`, or last. */
export function withKid(e: El, name: string, next: El | null, before: readonly string[] = []): El {
  const at = e.kids.findIndex((k) => k.name === name);
  const kids = e.kids.filter((k) => k.name !== name);
  if (next === null) return { ...e, kids };
  if (at >= 0) kids.splice(at, 0, next);
  else {
    const b = kids.findIndex((k) => before.includes(k.name));
    kids.splice(b < 0 ? kids.length : b, 0, next);
  }
  return { ...e, kids };
}
