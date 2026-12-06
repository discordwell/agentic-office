// docProps/app.xml after a sheet operation: HeadingPairs names each group of TitlesOfParts with its count. The
// group that lists the worksheets lists them again in tab order; every other title is kept.
import type { OpenDocument } from "@agentic-office/contracts";
import type { PartName } from "@agentic-office/types";
import { partXml, type PartEdit } from "../opc/index.ts";
import {
  attributesOf,
  childElements,
  elementRange,
  escapeText,
  localName,
  spliceXml,
  tagName,
  textContent,
  type XmlSplice,
  type XmlTokens,
} from "../xml/index.ts";

const APP = "/docProps/app.xml" as PartName;

function child(t: XmlTokens, i: number, local: string): number | undefined {
  return childElements(t, i).find((k) => localName(tagName(t, k)) === local);
}

const prefixOf = (name: string): string => name.slice(0, name.length - localName(name).length);

interface Group {
  readonly count: number;
  /** The <vt:i4> or <vt:int> element that holds the count. */
  readonly countEl: number;
}

function groupsOf(t: XmlTokens, pairs: number): Group[] {
  const variants = childElements(t, pairs);
  const out: Group[] = [];
  for (let g = 0; g + 1 < variants.length; g += 2) {
    const size = variants[g + 1];
    const countEl = size === undefined ? undefined : childElements(t, size)[0];
    if (countEl === undefined) continue;
    out.push({ count: Number(textContent(t, countEl)), countEl });
  }
  return out;
}

/**
 * app.xml with the worksheet group retitled from `before` to `after`, the worksheets' names in tab order before and
 * after the operation. Null when the file has no such group, or nothing changes.
 */
export function retitledApp(
  doc: OpenDocument,
  before: readonly string[],
  after: readonly string[],
): PartEdit | null {
  const read = partXml(doc, APP);
  if (read === undefined || !read.ok) return null;
  const t = read.xml.tokens;
  const heading = child(t, t.root, "HeadingPairs");
  const titles = child(t, t.root, "TitlesOfParts");
  const pairs = heading === undefined ? undefined : child(t, heading, "vector");
  const list = titles === undefined ? undefined : child(t, titles, "vector");
  if (pairs === undefined || list === undefined) return null;
  const items = childElements(t, list);
  const texts = items.map((k) => textContent(t, k));
  let at = 0;
  for (const g of groupsOf(t, pairs)) {
    const group = texts.slice(at, at + g.count);
    const sheets = group.length === before.length && group.every((x, i) => x === before[i]);
    if (!sheets) {
      at += g.count;
      continue;
    }
    if (before.length === after.length && before.every((x, i) => x === after[i])) return null;
    const first = items[at];
    const name = first === undefined ? `${prefixOf(tagName(t, list))}lpstr` : tagName(t, first);
    const splices: XmlSplice[] = [];
    const c = elementRange(t, g.countEl);
    const countName = tagName(t, g.countEl);
    splices.push({ ...c, text: `<${countName}>${after.length}</${countName}>` });
    const fresh = after.map((x) => `<${name}>${escapeText(x)}</${name}>`).join("");
    const head = items[at];
    const tail = items[at + group.length - 1];
    const end = t.start[t.pair[list] ?? list] ?? 0;
    const from = head === undefined ? end : elementRange(t, head).from;
    const to = tail === undefined || group.length === 0 ? from : elementRange(t, tail).to;
    splices.push({ from, to, text: fresh });
    const size = attributesOf(t, list).find((a) => a.name === "size");
    const total = texts.length - group.length + after.length;
    if (size !== undefined)
      splices.push({ from: size.valueStart, to: size.valueEnd, text: String(total) });
    return { part: APP, text: spliceXml(t.source, splices) };
  }
  return null;
}
