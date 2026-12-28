// What a line says of itself that it would have without saying it: a program can write what a style gives every line of
// that style onto each line once more. Such a property is none of the line's own.
import type { OpenDocument } from "@agentic-office/contracts";
import { mainDocumentPart, relationshipsOf } from "../opc/index.ts";
import { attr, child, children, namedPart, related, type Named } from "../wml/index.ts";
import { elementRange } from "../xml/index.ts";
import { propsIn } from "./props.ts";

type Values = ReadonlyMap<string, string>;
const OFF = /^(?:0|false|off)$/u;
/** The values of a property, by their names; one that is only on or off by that. Null for one that holds more than values. */
function valuesOf(xml: string): Values | null {
  const open = /^<[^>]*>/u.exec(xml)?.[0] ?? "";
  if (!/\/>$/u.test(open) && !/^<[^>]*><\//u.test(xml)) return null;
  const out = new Map([...open.matchAll(/\s([^\s=]+)=(?:"([^"]*)"|'([^']*)')/gu)].map((m) => [m[1] ?? "", m[2] ?? m[3] ?? ""] as const));
  if (out.size === 0) return new Map([["w:val", "on"]]);
  const own = out.get("w:val");
  return out.size === 1 && own !== undefined && /^(?:0|1|true|false|on|off)$/u.test(own) ? new Map([["w:val", OFF.test(own) ? "off" : "on"]]) : out;
}

/** What each paragraph style of a file gives its lines, with what it stands on and what the file gives all text. */
export function givenIn(doc: OpenDocument): (style: string | null) => ReadonlyMap<string, Values> {
  const n = namedPart(doc, related(relationshipsOf(doc, mainDocumentPart(doc)), "styles"));
  const done = new Map<string | null, ReadonlyMap<string, Values>>();
  if (n === null) return () => new Map();
  const styles = children(n, n.t.root).filter((c) => n.name[c] === "w:style" && attr(n, c, "w", "type") !== "character");
  const over = (under: ReadonlyMap<string, Values>, own: readonly { readonly name: string; readonly xml: string }[]): ReadonlyMap<string, Values> => {
    const out = new Map(under);
    for (const { name, xml } of own) {
      const values = valuesOf(xml);
      if (values === null) out.delete(name);
      else out.set(name, name === "w:spacing" || name === "w:ind" ? new Map([...(under.get(name) ?? []), ...values]) : values);
    }
    return out;
  };
  const propsOf = (el: number): ReturnType<typeof propsIn> => (el < 0 ? [] : propsIn(textOf(n, el)));
  const defaults = over(new Map(), propsOf(child(n, child(n, child(n, n.t.root, "w:docDefaults"), "w:pPrDefault"), "w:pPr")));
  const given = (id: string | null, seen: ReadonlySet<string>): ReadonlyMap<string, Values> => {
    const had = done.get(id);
    if (had !== undefined) return had;
    const el = id === null ? styles.find((c) => /^(?:1|true|on)$/u.test(attr(n, c, "w", "default") ?? "")) : styles.find((c) => attr(n, c, "w", "styleId") === id);
    if (el === undefined) return defaults;
    const on = child(n, el, "w:basedOn");
    const below = on < 0 ? undefined : attr(n, on, "w", "val");
    const made = over(below === undefined || seen.has(below) ? defaults : given(below, new Set([...seen, below])), propsOf(child(n, el, "w:pPr")));
    done.set(id, made);
    return made;
  };
  return (style) => given(style, new Set(style === null ? [] : [style]));
}
const textOf = (n: Named, el: number): string => {
  const { from, to } = elementRange(n.t, el);
  return n.t.source.slice(from, to);
};

/** What is the line's own though its style has it too: which style and list it is in, the look of its end, and a frame. */
const OWN: ReadonlySet<string> = new Set(["w:pStyle", "w:numPr", "w:rPr", "w:framePr"]);
/** The names of the properties of a line that its style gives it all the same. The indent of an item is its list's before its style's. */
export function saidTwice(pPr: string, given: (style: string | null) => ReadonlyMap<string, Values>, isItem: boolean): Set<string> {
  const own = propsIn(pPr);
  const id = own.find((p) => p.name === "w:pStyle")?.xml;
  const style = given(id === undefined ? null : (/\sw:val="([^"]*)"/u.exec(id)?.[1] ?? null));
  const out = new Set<string>();
  for (const { name, xml } of own) {
    if (OWN.has(name) || (isItem && name === "w:ind")) continue;
    const [mine, there] = [valuesOf(xml), style.get(name)];
    if (mine !== null && there !== undefined && [...mine].every(([k, v]) => there.get(k) === v)) out.add(name);
  }
  return out;
}
