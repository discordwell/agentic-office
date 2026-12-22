// The styles a join writes of its own, as markup: one that holds a file's document defaults, one that states a look over
// another style, and one for the paragraphs of a file that has no Normal.
import { RPR_ORDER } from "../revisions/write/format.ts";
import { PPR_ORDER } from "../revisions/write/para.ts";
import { escapeAttribute } from "../xml/index.ts";
import { over, unstated, type Look } from "./looks.ts";
import type { Kind } from "./sheet.ts";

/** The last children of CT_Style in schema order; every other goes before them (17.7.4.17). */
export const STYLE_ORDER: readonly string[] = ["w:pPr", "w:rPr", "w:tblPr", "w:trPr", "w:tcPr", "w:tblStylePr"];

const NS =
  ' xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml"';
const styleOpen = (kind: Kind, id: string, name: string): string =>
  `<w:style${NS} w:type="${kind}" w:customStyle="1" w:styleId="${id}"><w:name w:val="${escapeAttribute(name)}"/>`;

/** The style of a file's paragraphs that name none, where the file defines no Normal. */
export const plainStyle = (kind: Kind, id: string, name: string, base: string | null): string =>
  `${styleOpen(kind, id, name)}${base === null ? "" : `<w:basedOn w:val="${base}"/>`}<w:qFormat/></w:style>`;

/** The properties of a look under `at`, as the children of one element, in the order they are stated. */
function propsXml(look: Look, at: "p" | "r", order: readonly string[]): string {
  const els = new Map<string, string[]>();
  for (const [k, v] of look) {
    const m = new RegExp(`^${at}/([\\w]+)(?:([@.])(\\w*))?$`, "u").exec(k);
    if (m === null) continue;
    const name = m[1] ?? "";
    const part = m[2] === "@" ? ` w:${m[3]}="${escapeAttribute(v)}"` : m[2] === "." && name === "tabs" ? `<w:tab w:val="${v.split(" ")[0]}" w:leader="${v.split(" ")[1]}" w:pos="${m[3]}"/>` : v;
    els.set(name, [...(els.get(name) ?? []), part]);
  }
  const rank = (name: string): number => (order.indexOf(`w:${name}`) < 0 ? order.length : order.indexOf(`w:${name}`));
  return [...els]
    .sort((a, b) => rank(a[0]) - rank(b[0]))
    .map(([name, parts]) =>
      parts[0]?.startsWith(" ") === true
        ? `<w:${name}${parts.join("")}/>`
        : look.has(`${at}/${name}`) ? parts.join("") : `<w:${name}>${parts.join("")}</w:${name}>`,
    )
    .join("");
}

/** A style that holds one file's document defaults over another's: what only the other states is stated off. */
export function defaultsStyle(kind: Kind, id: string, name: string, own: Look, joined: Look): string {
  const off = [...joined.keys()].flatMap((k) => {
    const value = own.has(k) ? null : unstated(k);
    return value === null ? [] : [[k, value] as const];
  });
  return lookStyle(kind, id, name, over(new Map(off), own), null, '<w:uiPriority w:val="99"/><w:semiHidden/>');
}

/** A style that states a look and nothing else, over the style it is based on. */
export function lookStyle(kind: Kind, id: string, name: string, look: Look, base: string | null, more = ""): string {
  const pPr = propsXml(look, "p", PPR_ORDER);
  const rPr = propsXml(look, "r", RPR_ORDER);
  const based = base === null ? "" : `<w:basedOn w:val="${escapeAttribute(base)}"/>`;
  return `${styleOpen(kind, id, name)}${based}${more}${pPr === "" ? "" : `<w:pPr>${pPr}</w:pPr>`}${rPr === "" ? "" : `<w:rPr>${rPr}</w:rPr>`}</w:style>`;
}
