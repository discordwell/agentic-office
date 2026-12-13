// docProps/app.xml after a sheet operation: HeadingPairs names each group of TitlesOfParts with its count. The
// group that lists the worksheets lists them again in tab order; a title naming a deleted sheet goes, the rest stay.
import type { OpenDocument } from "@agentic-office/contracts";
import { quoteSheet, type PartName } from "@agentic-office/types";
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
  /** The group's two <vt:variant> elements: its name's and its count's. */
  readonly variants: readonly [number, number];
}

function groupsOf(t: XmlTokens, pairs: number): Group[] {
  const variants = childElements(t, pairs);
  const out: Group[] = [];
  for (let g = 0; g + 1 < variants.length; g += 2) {
    const [name, size] = [variants[g], variants[g + 1]];
    const countEl = size === undefined ? undefined : childElements(t, size)[0];
    if (name === undefined || size === undefined || countEl === undefined) continue;
    out.push({ count: Number(textContent(t, countEl)), countEl, variants: [name, size] });
  }
  return out;
}

/** A vector's size attribute set to `n`. */
function sized(t: XmlTokens, vector: number, n: number): XmlSplice[] {
  const size = attributesOf(t, vector).find((a) => a.name === "size");
  return size === undefined ? [] : [{ from: size.valueStart, to: size.valueEnd, text: String(n) }];
}

/**
 * app.xml with the worksheet group retitled from `before` to `after`, the worksheets' names in tab order before and
 * after the operation, and each other title that names a sheet gone from `after` (a name scoped to it, such as
 * 'Costs'!Print_Area) removed with its group's count, a group left empty with its heading. Null when the file has no
 * such group, or nothing changes.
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
  const gone = before.filter((x) => !after.includes(x));
  const named = (x: string): boolean =>
    gone.some((n) => x.startsWith(`${quoteSheet(n)}!`) || x.startsWith(`${n}!`));
  const same = before.length === after.length && before.every((x, i) => x === after[i]);
  const splices: XmlSplice[] = [];
  const groups = groupsOf(t, pairs);
  let [at, total, left, sheetsSeen] = [0, texts.length, groups.length, false];
  for (const g of groups) {
    const group = texts.slice(at, at + g.count);
    const sheets =
      !sheetsSeen && group.length === before.length && group.every((x, i) => x === before[i]);
    sheetsSeen ||= sheets;
    const countName = tagName(t, g.countEl);
    const count = (n: number): XmlSplice => ({
      ...elementRange(t, g.countEl),
      text: `<${countName}>${n}</${countName}>`,
    });
    if (sheets && !same) {
      const first = items[at];
      const name = first === undefined ? `${prefixOf(tagName(t, list))}lpstr` : tagName(t, first);
      splices.push(count(after.length));
      const fresh = after.map((x) => `<${name}>${escapeText(x)}</${name}>`).join("");
      const head = items[at];
      const tail = items[at + group.length - 1];
      const end = t.start[t.pair[list] ?? list] ?? 0;
      const from = head === undefined ? end : elementRange(t, head).from;
      const to = tail === undefined || group.length === 0 ? from : elementRange(t, tail).to;
      splices.push({ from, to, text: fresh });
      total += after.length - group.length;
    } else if (!sheets) {
      const drop = group.flatMap((x, i) => (named(x) ? [items[at + i] ?? -1] : []));
      if (drop.length > 0) {
        for (const el of drop) if (el >= 0) splices.push({ ...elementRange(t, el), text: "" });
        if (drop.length === g.count) {
          for (const v of g.variants) splices.push({ ...elementRange(t, v), text: "" });
          left--;
        } else splices.push(count(g.count - drop.length));
        total -= drop.length;
      }
    }
    at += g.count;
  }
  if (!sheetsSeen || splices.length === 0) return null;
  splices.push(...sized(t, list, total));
  if (left !== groups.length) splices.push(...sized(t, pairs, left * 2));
  return { part: APP, text: spliceXml(t.source, splices) };
}
