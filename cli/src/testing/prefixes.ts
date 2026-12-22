// A test's Office file with its namespaces named another way, as programs other than Office name them, and a part's
// markup back in Office's own prefixes. The words, the elements and what they mean stay the same, so a save of the one
// file and of the other must write the same parts.
import { readFileSync, writeFileSync } from "node:fs";
import {
  attributesOf,
  DEFAULT_LIMITS,
  openPackage,
  packageParts,
  partBytes,
  replaceParts,
  resolvePrefix,
  savePackage,
  tagName,
  TOKEN,
  tokenizeXml,
  type PackageKind,
  type PartEdit,
  type XmlTokens,
} from "@agentic-office/service/core";

/**
 * How the parts name their namespaces: ns0, ns1 … on the root; those on each element that uses them alone; the root's
 * own with no prefix, as its attributes cannot be; or each of Office's prefixes for the namespace of the next.
 */
export type Naming =
  | "numbered on the root"
  | "on each element"
  | "with no prefix for the root's"
  | "by each other's prefixes";

const XML = "http://www.w3.org/XML/1998/namespace";
const O = "http://schemas.openxmlformats.org";
const MS = "http://schemas.microsoft.com/office";
/** The prefixes Office writes. */
const OFFICE = new Map([
  [`${O}/wordprocessingml/2006/main`, "w"],
  [`${O}/officeDocument/2006/relationships`, "r"],
  [`${O}/markup-compatibility/2006`, "mc"],
  [`${O}/drawingml/2006/main`, "a"],
  [`${O}/drawingml/2006/picture`, "pic"],
  [`${O}/drawingml/2006/wordprocessingDrawing`, "wp"],
  [`${O}/officeDocument/2006/math`, "m"],
  [`${MS}/word/2010/wordml`, "w14"],
  [`${MS}/word/2012/wordml`, "w15"],
  [`${MS}/word/2016/wordml/cid`, "w16cid"],
  [`${MS}/word/2018/wordml/cex`, "w16cex"],
  [`${MS}/word/2010/wordprocessingShape`, "wps"],
  [`${MS}/word/2010/wordprocessingDrawing`, "wp14"],
  ["urn:schemas-microsoft-com:vml", "v"],
  ["urn:schemas-microsoft-com:office:office", "o"],
  [`${O}/drawingml/2006/chart`, "c"],
  [`${O}/presentationml/2006/main`, "p"],
]);

/** Attributes whose value is a list of prefixes, which a reader resolves as it does an element's (ECMA-376 Part 3). */
const LISTS = /^(?:Ignorable|MustUnderstand|ProcessContent|PreserveElements|PreserveAttributes|Requires)$/u;

/** A value that is a name itself, as xsi:type="dcterms:W3CDTF", whose prefix goes with its namespace too. */
const TYPE = "http://www.w3.org/2001/XMLSchema-instance";

const split = (q: string): readonly [string, string] => {
  const at = q.indexOf(":");
  return at < 0 ? ["", q] : [q.slice(0, at), q.slice(at + 1)];
};

/** The part with each namespace under the prefix `prefixOf` gives it, declared where `naming` says. */
function named(t: XmlTokens, prefixOf: (uri: string) => string, naming: Naming): string {
  const bare =
    naming === "with no prefix for the root's"
      ? resolvePrefix(t, t.root, split(tagName(t, t.root))[0])
      : undefined;
  const used = new Map<string, string>();
  const parts: string[] = [];
  let rootAt = -1;
  for (let i = 0; i < t.count; i++) {
    const kind = t.kind[i];
    const raw = t.source.slice(t.start[i], t.start[i + 1]);
    if (kind === TOKEN.end) {
      parts.push(`</${tag(t, t.pair[i] ?? i, new Map())}>`);
      continue;
    }
    if (kind !== TOKEN.start && kind !== TOKEN.empty) {
      parts.push(raw);
      continue;
    }
    const here = new Map<string, string>();
    const open = `<${tag(t, i, here)}`;
    const attrs = attributesOf(t, i)
      .filter((a) => a.name !== "xmlns" && !a.name.startsWith("xmlns:"))
      .map((a) => {
        const [prefix, local] = split(a.name);
        const name = prefix === "" ? local : `${mapped(t, i, prefix, here)}:${local}`;
        const value = LISTS.test(local)
          ? a.raw
              .split(/\s+/u)
              .filter((p) => p !== "")
              .map((p) => {
                const [q, rest] = split(p.includes(":") ? p : `${p}:`);
                return `${mapped(t, i, q, here)}${rest === "" ? "" : `:${rest}`}`;
              })
              .join(" ")
          : local === "type" && resolvePrefix(t, i, prefix) === TYPE && a.raw.includes(":")
            ? `${mapped(t, i, split(a.raw)[0], here)}:${split(a.raw)[1]}`
            : a.raw;
        return ` ${name}="${value.replaceAll('"', "&quot;")}"`;
      });
    for (const [p, uri] of here) used.set(p, uri);
    if (rootAt < 0) rootAt = parts.length + 1;
    parts.push(open, naming === "on each element" ? declared(here) : "", ...attrs, kind === TOKEN.empty ? "/>" : ">");
  }
  if (naming !== "on each element") parts[rootAt] = declared(used);
  return parts.join("");

  function mapped(tokens: XmlTokens, i: number, prefix: string, into: Map<string, string>): string {
    const uri = resolvePrefix(tokens, i, prefix);
    if (uri === undefined) throw new Error(`the prefix ${prefix} is not declared`);
    if (uri === XML) return "xml";
    const to = prefixOf(uri);
    into.set(to, uri);
    return to;
  }
  function tag(tokens: XmlTokens, i: number, into: Map<string, string>): string {
    const [prefix, local] = split(tagName(tokens, i));
    const uri = resolvePrefix(tokens, i, prefix) ?? "";
    if (uri === bare) into.set("", uri);
    return uri === "" || uri === bare ? local : `${mapped(tokens, i, prefix, into)}:${local}`;
  }
}

const declared = (names: ReadonlyMap<string, string>): string =>
  [...names]
    .sort(([a], [b]) => (a < b ? -1 : 1))
    .map(([p, uri]) => ` xmlns${p === "" ? "" : `:${p}`}="${uri}"`)
    .join("");

function tokens(xml: string): XmlTokens {
  const read = tokenizeXml(xml);
  if (!read.ok) throw new Error(JSON.stringify(read));
  return read.tokens;
}

/** The part's markup in Office's prefixes, declared on its root, so two ways of naming the same parts read alike. */
export function officePrefixes(xml: string): string {
  const others = new Map<string, string>();
  const of = (uri: string): string => {
    const known = OFFICE.get(uri) ?? others.get(uri);
    if (known !== undefined) return known;
    const made = `x${[...uri].reduce((n, c) => (n * 31 + c.charCodeAt(0)) % 99991, 7)}`;
    others.set(uri, made);
    return made;
  };
  return named(tokens(xml), of, "numbered on the root");
}

/** The file on disk with every part's namespaces named `naming`'s way, its relationships and content types too. */
export function renamePrefixes(file: string, naming: Naming, kind: PackageKind = "wordprocessing"): void {
  const opened = openPackage(new Uint8Array(readFileSync(file)), DEFAULT_LIMITS, [kind]);
  if (!opened.ok) throw new Error(opened.refusal.detail);
  const edits: PartEdit[] = [];
  for (const part of packageParts(opened.doc)) {
    if (part.xml === null) continue;
    const numbers = new Map<string, string>();
    const prefix = (uri: string): string => {
      const at = naming === "by each other's prefixes" ? [...OFFICE.keys()].indexOf(uri) : -1;
      const had = numbers.get(uri) ?? (at < 0 ? `ns${numbers.size}` : [...OFFICE.values()].at(at - 1));
      numbers.set(uri, had ?? "");
      return had ?? "";
    };
    edits.push({ part: part.name, text: named(part.xml.tokens, prefix, naming) });
  }
  const r = replaceParts(opened.doc, edits);
  if (!r.ok) throw new Error(r.refusal.detail);
  writeFileSync(file, savePackage(r.doc));
}

/** Each XML part of the file by its name, as its bytes stand or in Office's prefixes. */
export function partsOf(file: string, kind: PackageKind, as: "written" | "office"): Record<string, string> {
  const opened = openPackage(new Uint8Array(readFileSync(file)), DEFAULT_LIMITS, [kind]);
  if (!opened.ok) throw new Error(opened.refusal.detail);
  return Object.fromEntries(
    packageParts(opened.doc).flatMap(({ name, xml }) => {
      const read = xml === null ? undefined : partBytes(opened.doc, name);
      if (read?.ok !== true) return [];
      const text = new TextDecoder().decode(read.bytes);
      return [[name, as === "office" ? officePrefixes(text) : text]];
    }),
  );
}

/** Each prefix a part's mc:Ignorable or mc:Choice names that nothing round it declares, as `part prefix`. */
export function undeclared(file: string): string[] {
  const opened = openPackage(new Uint8Array(readFileSync(file)), DEFAULT_LIMITS);
  if (!opened.ok) return [opened.refusal.detail];
  return packageParts(opened.doc).flatMap(({ name, xml }) => {
    if (xml === null) return [];
    const t = xml.tokens;
    return Array.from({ length: t.count }, (_, i) => i)
      .filter((i) => t.kind[i] === TOKEN.start || t.kind[i] === TOKEN.empty)
      .flatMap((i) =>
        attributesOf(t, i)
          .filter((a) => LISTS.test(split(a.name)[1]))
          .flatMap((a) => a.raw.split(/\s+/u))
          .map((p) => split(p.includes(":") ? p : `${p}:`)[0])
          .filter((p) => p !== "" && resolvePrefix(t, i, p) === undefined)
          .map((p) => `${name} ${p}`),
      );
  });
}
